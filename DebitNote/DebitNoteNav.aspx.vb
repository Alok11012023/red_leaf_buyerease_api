Namespace BuyerEaseBH

    Partial Class DebitNoteNav
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public Dataset As New DataSet
        Public dtDtl, dtInvoice As DataTable
        Public TaxStatus As Boolean = False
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
            strSql = "Select DNHdr.pRowID, DNHdr.DNNo, ISNULL(DNHdr.DNRefNo,'') as DNRefNo, DNHdr.DNDt, DNHdr.DNDueDt, " & _
              IIf(TaxStatus = False, "  DNHdr.DNAmount, ", "  isnull(DNHdr.TaxAmount,0) TaxAmount,isnull(DNHdr.DNAmount,0) as TotalAmount,convert(numeric(18,2),(CASE WHEN DNHdr.NetAmount IS NULL THEN isnull(dnhdr.DNAmount,0) else isnull(DNHdr.NetAmount ,0) END )) DNAmount, ") & _
                "  DNHdr.DNRemarks, " & _
                " DNHdr.AssociateTypeID, DNHdr.AssoID, ISNULL(Asso.DisplayName,'') as AssoName,ISNULL(BankID,'') As BankID,CompanyID, " & _
                " Asso.DisplayName + ' ('+ sys.SubDescr +')' As RaisedTo, " & _
                " ISNULL(DNHdr.DepartmentID,'') as DepartmentID, ISNULL(GenDept.MainDescr,'') as DepartmentName, " & _
                " ISNULL(DNHdr.AssoContactID,'') As AssoContactID, ISNULL(AssoBuy.DisplayName,'') as AssoContactName, " & _
                " ISNULL(DNHdr.CurrencyID,'') as CurrencyID, " & _
                " CurrencyDescr = (Case ISNULL(gdCurr.Abbrv,'') When '' Then ISNULL(gdCurr.MainDescr,'') Else ISNULL(gdCurr.Abbrv,'') End), " & _
                " ReceivedTD = ISNULL((Select SUM( (DNRcptDtl.RcptAmount+DNRcptDtl.WaivedAmount) / (Case When DNRcptDtl.CurrConv > 0 Then DNRcptDtl.CurrConv Else 1 End) ) " & _
                "           From DNRcptDtl " & _
                "           Inner Join DNRcptHdr on DNRcptHdr.pRowID = DNRcptDtl.RcptHdrID And DNRcptHdr.Status <> 50 " & _
                "           Inner Join DNDtl on DNRcptDtl.DNDtlID=DNDtl.pRowID " & _
                "           Where DNDtl.DNHdrID = DNHdr.pRowID),0), " & _
                " ClaimSettled = ISNULL((Select Sum(cDtl.AdjustNow) From DNDtl " & _
                "       Inner Join ClaimBHAdjustDtl cDtl on cDtl.DNDtlID = DNDtl.pRowID " & _
                "       Where DNDtl.DNHdrID = DNHdr.pRowID), 0), " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ", DNHdr.recAddDt) As recAddDt, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ", DNHdr.recDt) As recDt, " & _
                " ISNULL(um.UserName,'') As recUserName, DNHdr.Status " & _
                " From DNHdr " & _
                " Inner Join sysData22 sys on sys.GenID='31' And sys.MainID='10' And sys.SubID = DNHdr.AssociateTypeID " & _
                " Inner Join AssoHeader Asso On Asso.pRowID = DNHdr.AssoID  " & _
                " Left Join AssoContact AssoBuy On AssoBuy.pRowID = DNHdr.AssoContactID " & _
                " Left Join AssoDepartment aDept On aDept.pRowID = DNHdr.DepartmentID " & _
                " Left Join GenMst GenDept On GenDept.pGenRowID = aDept.DeptID " & _
                " Left Join GenMst gdCurr on gdCurr.pGenRowID = DNHdr.CurrencyID " & _
                " Left Join UserMaster um On um.pUserID = DNHdr.recUser " & _
                " Where 1=1 "

            If strList <> "" Then strSql &= " And " & strList
            If CommonFxn.User.ContactType > 0 Then
                strSql &= " And Convert(int,DNHdr.AssociateTypeID) = " & CommonFxn.User.ContactType & " " & _
                    " And DNHdr.AssoID = '" & CommonFxn.User.ContactID & "' "
                If Trim(CommonFxn.User.AssoContactID) <> "" Then strSql &= " And DNHdr.AssoContactID = '" & Trim(CommonFxn.User.AssoContactID) & "' "
            End If

            ' -- Quick Search ----------------------------------------
            If Trim(txtSearch.Value) <> "" Or Trim(arrParamString(47)) <> "" Then
                strValue = IIf(Trim(txtSearch.Value) <> "", Trim(txtSearch.Value), Trim(arrParamString(47)))
                strSql &= " And ( DNHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or DNHdr.pRowID in (select distinct DNHdrID from DNDtl inner join InvoiceHdr on DNDtl.InvHdrID=InvoiceHdr.pRowID where InvoiceHdr.invNo Like '%" & Replace(Trim(strValue), "'", "''") & "%') " & _
                    " Or DNHdr.pRowID Like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                    " Or ISNULL(DNHdr.DNNo,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(DNHdr.DNRefNo,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(DNHdr.DNRemarks,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(Asso.DisplayName,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(sys.SubDescr,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(GenDept.MainDescr,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(AssoBuy.DisplayName,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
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
                strValue = IIf(Val(arrParamString(24)) = 99, "DNHdr.recAddDt", IIf(Val(arrParamString(24)) = 98, "DNHdr.recDt", IIf(Val(arrParamString(24)) = 2, "ISNULL(DNHdr.DNDueDt,DNHdr.DNDt)", "DNHdr.DNDt")))
                strSql &= " And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    " And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

            ElseIf Val(arrParamString(24)) > 10 And Val(arrParamString(24)) < 40 Then
                If Val(arrParamString(24)) > 30 Then            ' 32 - FCR Date; 33 - Payment Due Date; 34 - Document Sent Date; 35 - Document Receiving Date; 36 - Payment Date
                    strValue = IIf(Val(arrParamString(24)) = 36, "iHdr.PayDt", IIf(Val(arrParamString(24)) = 35, "iHdr.DocRcptDt", IIf(Val(arrParamString(24)) = 34, "iHdr.DocSentDt", IIf(Val(arrParamString(33)) = 33, "iHdr.PaymentDueDt", "iHdr.FCRDate"))))
                ElseIf Val(arrParamString(24)) > 20 Then        ' 21 - ETD; 22 - ETA; 23 - Sailed Out; 24 - In-store; 25 - AWB/BL Date
                    strValue = IIf(Val(arrParamString(24)) = 25, "vAWB.AwbDate", IIf(Val(arrParamString(24)) = 24, "VH.ActETA", IIf(Val(arrParamString(24)) = 23, "VH.ActETD", IIf(Val(arrParamString(24)) = 22, "VH.ETA", "VH.ActETD"))))
                Else                                            ' 11 - Date of Invoice; 12 - Date of Good Received; 13 - Date of Document Received; 14 - Ex-factory Date
                    strValue = IIf(Val(arrParamString(24)) = 14, "iHdr.ExFactoryDt", IIf(Val(arrParamString(24)) = 13, "iHdr.DcoumentRecDt", IIf(Val(arrParamString(24)) = 12, "iHdr.GoodRecDt", "iHdr.InvDt")))
                End If
                If Trim(strValue) <> "" Then
                    strSql &= " And DNHdr.pRowID in (Select DNDtl.DNHdrID From DNDtl " & _
                        " Inner Join InvoiceHdr iHdr on iHdr.pRowID = DNDtl.InvHdrID " & _
                        " Inner Join VesselAwbDtl vAWB on vAWB.pRowID = iHdr.AWBNo " & _
                        " Inner Join VesselHeader VH on VH.pRowID = vAWB.VesselHdrID " & _
                        " Where DNDtl.DNHdrID = DNHdr.pRowID " & _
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
            ' -- End - Status ----------------------------------------

            ' -- Selection Criteria ----------------------------------
            ' Customer; Buyer; Department; Customer Country
            strSql &= FrontObject.GetMultiSelectionHelp("DNHdr.AssoID ", Trim(arrParamString(81)), "Convert(int,DNHdr.AssociateTypeID) = 1 ##WHERE##")
            strSql &= FrontObject.GetMultiSelectionHelp("DNHdr.AssoContactID ", Trim(arrParamString(83)), "Convert(int,DNHdr.AssociateTypeID) = 1 ##WHERE##")
            strSql &= FrontObject.GetMultiSelectionHelp("DNHdr.DepartmentID ", Trim(arrParamString(84)), "Convert(int,DNHdr.AssociateTypeID) = 1 ##WHERE##")
            strSql &= FrontObject.GetMultiSelectionHelp("aAddr.CountryID ", Trim(arrParamString(85)), "Convert(int,DNHdr.AssociateTypeID) = 1 " & _
                                                                " And DNHdr.AssoID in (Select aAddr.AssoID From AssoAddress aAddr " & _
                                                                " Where aAddr.AssoID = DNHdr.AssoID And aAddr.AddrType = '01' ##WHERE## )")

            ' Vendor; Vendor Contact; Vendor Country; Vendor Zone
            strSql &= FrontObject.GetMultiSelectionHelp("DNHdr.AssoID ", Trim(arrParamString(82)), "Convert(int,DNHdr.AssociateTypeID) = 2 ##WHERE##")
            strSql &= FrontObject.GetMultiSelectionHelp("DNHdr.AssoContactID ", Trim(arrParamString(86)), "Convert(int,DNHdr.AssociateTypeID) = 2 ##WHERE##")
            strSql &= FrontObject.GetMultiSelectionHelp("aAddr.CountryID ", Trim(arrParamString(87)), "Convert(int,DNHdr.AssociateTypeID) = 2 " & _
                                                                " And DNHdr.AssoID in (Select aAddr.AssoID From AssoAddress aAddr " & _
                                                                " Where aAddr.AssoID = DNHdr.AssoID And aAddr.AddrType = '01' ##WHERE## )")
            strSql &= FrontObject.GetMultiSelectionHelp("aAddr.ZoneID ", Trim(arrParamString(88)), "Convert(int,DNHdr.AssociateTypeID) = 2 " & _
                                                                " And DNHdr.AssoID in (Select aAddr.AssoID From AssoAddress aAddr " & _
                                                                " Where aAddr.AssoID = DNHdr.AssoID And aAddr.AddrType = '01' ##WHERE## )")

            strSql &= FrontObject.GetMultiSelectionHelp("DNHdr.CurrencyID ", Trim(arrParamString(82)))

            ' -- End - Selection Criteria ----------------------------
            ' == End - Advance Search ======================================================================

            strSql = "Select tbl.* from (" & strSql & ") tbl Where 1=1 "
            If Val(arrParamString(27)) > 0 Then     ' Payment Status
                Select Case Val(arrParamString(27))
                    Case 1                  ' 1 - Payment Not Received
                        strSql &= " And (tbl.ReceivedTD <= 0 And tbl.ReceivedTD + tbl.ClaimSettled < tbl.DNAmount And tbl.Status < 50) "
                    Case 2                  ' 2 - Part Payment Received
                        strSql &= " And (tbl.ReceivedTD > 0 And tbl.ReceivedTD + tbl.ClaimSettled < tbl.DNAmount And tbl.Status < 50)"
                    Case 3                  ' 3 - Short Payment Received
                        strSql &= " And (tbl.ReceivedTD > 0 And tbl.ReceivedTD + tbl.ClaimSettled < tbl.DNAmount And tbl.Status >= 50)"
                    Case 7                  ' 7 - Claims Settled
                        strSql &= " And (tbl.ClaimSettled > 0)"
                    Case 9                  ' 9 - Full Payment Received
                        strSql &= " And (tbl.ReceivedTD + tbl.ClaimSettled >= tbl.DNAmount OR (tbl.ReceivedTD + tbl.ClaimSettled >= 0 And tbl.Status >= 50) )"
                End Select
            End If
            strSql &= " Order By tbl.pRowID Desc"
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
            ' btnRework.Visible = False
            '  btnCancel.Visible = False
            '  btnClose.Visible = False
            '  btnRemove.Visible = False

            If IsNothing(dtDtl) Then Exit Sub
            If dtDtl.Rows.Count < 1 Then Exit Sub

            Dim strSql, strValue, strAnchorDebitEntry, strAnchorInvoiceEntry, strAnchorAWBEntry, strAnchorVesselEntry, strDebitRowID As String
            Dim intLoop, intStartRow, j, intRework As Integer
            Dim blnApprove, blnDelete, blnDebitNoteRepeat, blnShowClaim As Boolean

            blnApprove = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020")
            blnDelete = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")
            blnShowClaim = Val(CommonFxn.GetValidationValue(51)) > 0

            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

            ' ---------------- Heading -----------------------------------------------------------------
            Response.Write("<tr>")
            If TaxStatus = False Then
                Response.Write("<td nowrap colspan='" & (10 + IIf(blnShowClaim, 1, 0)) & "' align='center' valign='middle' class='silver BorderLeftSilver BorderRightSilver BorderBottomWhite BorderTopSilver Bold XXSmall'>Commission Note Details</td>")
            Else
                Response.Write("<td nowrap colspan='" & (10 + 2 + IIf(blnShowClaim, 1, 0)) & "' align='center' valign='middle' class='silver BorderLeftSilver BorderRightSilver BorderBottomWhite BorderTopSilver Bold XXSmall'>Commission Note Details</td>")
            End If
            Response.Write("<td nowrap colspan='7' align='center' valign='middle' class='silver BorderRightWhite BorderBottomWhite BorderTopSilver Bold XXSmall'>Invoice Details</td>")
            Response.Write("<td nowrap colspan='2' align='center' valign='middle' class='silver BorderRightWhite BorderBottomWhite BorderTopSilver Bold XXSmall'>BL / AWB</td>")
            Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver Bold XXSmall'>Container No.</td>")
            Response.Write("<td nowrap colspan='2' align='center' valign='middle' class='silver BorderRightSilver BorderBottomWhite BorderTopSilver Bold XXSmall'>Vessel</td>")
            If (blnApprove Or blnDelete) And dtDtl.Rows.Count > 0 Then
                Response.Write("<td rowspan='2' valign='middle' align='center' class='silver BorderRightSilver BorderTopSilver Bold XXSmall'>Select")
                Response.Write("<br /><input type='checkbox' id='chkAll' name='chkAll' value='1' onclick=SetArrayNValueByID('chkRemAdd','chk',this.checked,'hdCheckBoxCount',true) />")
                Response.Write("</td>")
            End If
            Response.Write("</tr>")

            Response.Write("<tr>")
            Response.Write("<td align='center' valign='middle' class='silver BorderLeftSilver BorderRightWhite'>&nbsp;</td>")
            Response.Write("<td colspan='3' nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Number</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Date</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Due Date</td>")
            Response.Write("<td nowrap colspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Raised To</td>")
            If TaxStatus = False Then
                Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Commission<br />Amount</td>")
            Else
                Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Tax<br />Amount</td>")
                Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Total<br />Amount</td>")
                Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Net<br />Amount</td>")
            End If
            If blnShowClaim Then Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Claims<br />Settled</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightSilver Bold XXSmall'>Recieved<br />Till Date</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Number</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Date</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Party</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Invoice<br/> Amount</td>")
            Response.Write("<td colspan='2' nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Commission<br/> Amount</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>LR</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Number</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall' Bold XXSmall>Date</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Name</td>")
            Response.Write("<td nowrap align='center' valign='middle'  class='silver BorderRightSilver Bold XXSmall'>Sailed-out<br />Date</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------------------

            ' ---------------------------- Columns Value -----------------------------------------------
            strDebitRowID = ""
            intStartRow = (intSelectedPage * intPageSize)
            For j = intStartRow To dtDtl.Rows.Count - 1
                If j >= ((intSelectedPage + 1) * intPageSize) Then Exit For
                ' -- Load PO Item Details ------------------------------------------
                strSql = " Select ISNULL(DNDtl.pRowID,'') As DtlID,  " & _
                   IIf(TaxStatus = False, " ISNULL(DNDtl.DNAmount,0) As DNAmount,", " isnull( DNHdr.TaxAmount,0) TaxAmount,isnull(DNHdr.DNAmount,0) as TotalAmount,isnull(dnhdr.NetAmount,0) as DNAmount ,") & _
                    " " & _
                    " ISNULL(dn.AssoID2,'') As AssoID2, ISNULL(AH.DisplayName,'') As Party, " & _
                    " ISNULL(dn.InvAmount,0) As InvAmount, ISNULL(dn.CommissionAmount,0) As CommissionAmount, " & _
                    " ISNULL(dn.CurrencyID,'') As CurrencyID, " & _
                    " CurrencyDescr = (Case ISNULL(gdCurr.Abbrv,'') When '' Then ISNULL(gdCurr.MainDescr,'') Else ISNULL(gdCurr.Abbrv,'') End), " & _
                    " " & _
                    " ISNULL(iHdr.pRowID,'') As InvoiceID, ISNULL(iHdr.InvNo,'') As InvNo, iHdr.InvDt, ISNULL(umLR.UserName,'') As LR, " & _
                    " ISNULL(vAwb.pRowID,'') as AWBID, ISNULL(vAwb.AWBNo,'') As AWBNo, vAwb.AWBDate, " & _
                    " dbo.GetContainerStringFromInvoice(iHdr.pRowID) As ContainerNo, " & _
                    " ISNULL(VH.pRowID,'') as VesselID, ISNULL(VH.VesselDescr,'') As VesselDescr, VH.ETD, VH.ActETD " & _
                    " " & _
                    " From DNHdr " & _
                    " Left Join DNDtl on DNDtl.DNHdrID = DNHdr.pRowID " & _
                    " Left Join DNInvoiceDtl dn on DNHdr.AssociateTypeID = dn.AssociateTypeID " & _
                    "           And DNHdr.AssoID = dn.AssoID And DNDtl.InvHdrID = dn.InvHdrID " & _
                    " Left Join InvoiceHdr iHdr on iHdr.pRowID=DNDtl.InvHdrID " & _
                    " Left Join VesselAwbDtl vAWB on Vawb.pRowID=iHdr.AwbNo " & _
                    " Left Join VesselHeader VH on VH.pRowID=Vawb.VesselHdrID " & _
                    " Left Join AssoHeader AH on AH.pRowID=dn.AssoId2 " & _
                    " Left Join SubTeamHeader umLR on umLR.pRowID=iHdr.LrID " & _
                    " Left Join GenMst gdCurr on gdCurr.pGenRowID=dn.CurrencyID " & _
                    " Where DNHdr.pRowID = '" & Trim(dtDtl.Rows(j).Item("pRowID")) & "' " & _
                    " Order By DNDtl.pRowID "
                Dataset = CommonFxn.GetData(strSql)
                dtInvoice = Dataset.Tables(0)
                ' ------------------------------------------------------------------

                For intLoop = 0 To dtInvoice.Rows.Count - 1
                    blnDebitNoteRepeat = dtDtl.Rows(j).Item("pRowID") = Trim(strDebitRowID)
                    ' strAnchorDebitEntry = "javascript:CallForm(" & Chr(34) & "DBN" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," & Chr(34) & Chr(34) & "," & Chr(34) & Chr(34) & ")"
                    strAnchorDebitEntry = "javascript:jsCallMasterForm(" & Chr(34) & "DEBITNOTE_ENTRY" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," & Chr(34) & Chr(34) & "," & Chr(34) & Chr(34) & "," & Chr(34) & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & ")"

                    If Trim(dtInvoice.Rows(intLoop).Item("DtlID")) = "" Then
                        strAnchorInvoiceEntry = strAnchorDebitEntry
                        strAnchorAWBEntry = strAnchorDebitEntry
                        strAnchorVesselEntry = strAnchorDebitEntry
                    Else

                        ' strAnchorInvoiceEntry = "javascript:CallForm(" & Chr(34) & "INVENT" & Chr(34) & "," & Chr(34) & Trim(dtInvoice.Rows(intLoop).Item("InvoiceID")) & Chr(34) & "," & Chr(34) & Chr(34) & "," & Chr(34) & Chr(34) & ")"
                        strAnchorInvoiceEntry = "javascript:jsCallMasterForm(" & Chr(34) & "INVE" & Chr(34) & "," & Chr(34) & Trim(dtInvoice.Rows(intLoop).Item("InvoiceID")) & Chr(34) & ")"
                        '  strAnchorAWBEntry = "javascript:CallForm(" & Chr(34) & "AWB" & Chr(34) & "," & Chr(34) & Trim(dtInvoice.Rows(intLoop).Item("VesselID")) & Chr(34) & "," & Chr(34) & Trim(dtInvoice.Rows(intLoop).Item("AWBID")) & Chr(34) & ")"
                        strAnchorAWBEntry = "javascript:jsCallMasterForm(" & Chr(34) & "VESS_AWB" & Chr(34) & "," & Chr(34) & Trim(dtInvoice.Rows(intLoop).Item("AWBID")) & Chr(34) & "," & Chr(34) & Trim(dtInvoice.Rows(intLoop).Item("VesselID")) & Chr(34) & "," & Chr(34) & "301034000" & Chr(34) & ")"
                        ' strAnchorVesselEntry = "javascript:CallForm(" & Chr(34) & "VESSEL" & Chr(34) & "," & Chr(34) & Trim(dtInvoice.Rows(intLoop).Item("VesselID")) & Chr(34) & ")"
                        strAnchorVesselEntry = "javascript:jsCallMasterForm(" & Chr(34) & "VESS" & Chr(34) & "," & Chr(34) & Trim(dtInvoice.Rows(intLoop).Item("VesselID")) & Chr(34) & "," & Chr(34) & Chr(34) & "," & Chr(34) & "1" & Chr(34) & ")"

                    End If

                    Response.Write("<tr>")
                    If Not blnDebitNoteRepeat Then
                        ' Icon
                        strValue = FrontObject.PurchaseOrderStatus(Val(dtDtl.Rows(j).Item("Status")), FrontCommon.StatusType.Caption)
                        Response.Write("<td nowrap  rowspan='" & dtInvoice.Rows.Count & "' align='center' valign='top' class='BorderLeftSilver BorderRight BorderTopSilver XXSmall'>")
                        Response.Write("    <img title='" & strValue & "' alt='" & strValue & "' src='" & FrontObject.PurchaseOrderStatus(Val(dtDtl.Rows(j).Item("Status"))) & "' />")
                        Response.Write("</td>")

                        ' Temp DN No.
                        Response.Write("<td nowrap rowspan='" & dtInvoice.Rows.Count & "' align='center' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                        Response.Write("<a class='questions' href='" & strAnchorDebitEntry & "'>" & FrontObject.removeZeros(Trim(dtDtl.Rows(j).Item("pRowID")), 3) & "</a>")
                        Response.Write("&nbsp;</td>")

                        ' DN No.
                        Response.Write("<td nowrap rowspan='" & dtInvoice.Rows.Count & "' align='left' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                        Response.Write("<a class='questions' href='" & strAnchorDebitEntry & "'>" & Trim(dtDtl.Rows(j).Item("DNNo")) & "</a>")
                        Response.Write("&nbsp;</td>")

                        ' DN No.
                        Response.Write("<td nowrap rowspan='" & dtInvoice.Rows.Count & "' align='left' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                        Response.Write("<a class='questions' href='" & strAnchorDebitEntry & "'>" & Trim(dtDtl.Rows(j).Item("DNRefNo")) & "</a>")
                        Response.Write("&nbsp;</td>")

                        ' DN Date
                        Response.Write("<td nowrap rowspan='" & dtInvoice.Rows.Count & "' align='left' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                        Response.Write("<a class='questions' href='" & strAnchorDebitEntry & "'>" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("DNDt"), intDtFormat, True) & "</a>")
                        Response.Write("&nbsp;</td>")

                        ' DN Due Date
                        Response.Write("<td nowrap rowspan='" & dtInvoice.Rows.Count & "' align='left' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                        Response.Write("<a class='questions' href='" & strAnchorDebitEntry & "'>")
                        If Not IsDBNull(dtDtl.Rows(j).Item("DNDueDt")) Then
                            Response.Write(CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("DNDueDt"), intDtFormat, True))
                        Else
                            Response.Write(CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("DNDt"), intDtFormat, True) & "<sup class='ErrorMessage'>*</sup>")
                        End If
                        Response.Write("</a>")
                        Response.Write("&nbsp;</td>")

                        ' Raised To 
                        Response.Write("<td rowspan='" & dtInvoice.Rows.Count & "' align='left' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                        Response.Write("<a class='questions' href='" & strAnchorDebitEntry & "'>" & Trim(dtDtl.Rows(j).Item("RaisedTo")) & "</a>")
                        Response.Write("&nbsp;</td>")

                        ' Contact
                        strValue = ""
                        If Trim(dtDtl.Rows(j).Item("AssoContactName")) <> "" Then strValue &= Trim(dtDtl.Rows(j).Item("AssoContactName"))
                        If Trim(dtDtl.Rows(j).Item("AssoContactName")) <> "" And Trim(dtDtl.Rows(j).Item("DepartmentName")) <> "" Then strValue &= " ("
                        If Trim(dtDtl.Rows(j).Item("DepartmentName")) <> "" Then strValue &= Trim(dtDtl.Rows(j).Item("DepartmentName"))
                        If Trim(dtDtl.Rows(j).Item("AssoContactName")) <> "" And Trim(dtDtl.Rows(j).Item("DepartmentName")) <> "" Then strValue &= ")"
                        Response.Write("<td rowspan='" & dtInvoice.Rows.Count & "' align='left' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                        Response.Write("<a class='questions' href='" & strAnchorDebitEntry & "'>" & Trim(strValue) & "</a>")
                        Response.Write("&nbsp;</td>")

                        If TaxStatus = False Then
                            ' Debit Amount
                            Response.Write("<td nowrap rowspan='" & dtInvoice.Rows.Count & "' align='right' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                            Response.Write("<a class='questions' href='" & strAnchorDebitEntry & "'>" & dtDtl.Rows(j).Item("CurrencyDescr") & " " & Format(dtDtl.Rows(j).Item("DNAmount"), "##,##0.00") & "</a>")
                            Response.Write("&nbsp;</td>")
                        Else
                            'Tax Amount
                            Response.Write("<td nowrap rowspan='" & dtInvoice.Rows.Count & "' align='right' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                            Response.Write("<a class='questions' href='" & strAnchorDebitEntry & "'>" & dtDtl.Rows(j).Item("CurrencyDescr") & " " & Format(dtDtl.Rows(j).Item("TaxAmount"), "##,##0.00") & "</a>")
                            Response.Write("&nbsp;</td>")
                            'Total Amount
                            Response.Write("<td nowrap rowspan='" & dtInvoice.Rows.Count & "' align='right' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                            Response.Write("<a class='questions' href='" & strAnchorDebitEntry & "'>" & dtDtl.Rows(j).Item("CurrencyDescr") & " " & Format(dtDtl.Rows(j).Item("TotalAmount"), "##,##0.00") & "</a>")
                            Response.Write("&nbsp;</td>")
                            'Net Amount
                            Response.Write("<td nowrap rowspan='" & dtInvoice.Rows.Count & "' align='right' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                            Response.Write("<a class='questions' href='" & strAnchorDebitEntry & "'>" & dtDtl.Rows(j).Item("CurrencyDescr") & " " & Format(dtDtl.Rows(j).Item("DNAmount"), "##,##0.00") & "</a>")
                            Response.Write("&nbsp;</td>")
                        End If

                        If blnShowClaim Then ' Claims Settled
                            Response.Write("<td nowrap rowspan='" & dtInvoice.Rows.Count & "' align='right' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                            Response.Write("<a class='questions' href='" & strAnchorDebitEntry & "'>" & IIf(dtDtl.Rows(j).Item("ClaimSettled") > 0, Format(dtDtl.Rows(j).Item("ClaimSettled"), "##,##0.00"), "&nbsp;") & "</a>")
                            Response.Write("&nbsp;</td>")
                        End If
                        ' Received Amount
                        Response.Write("<td nowrap rowspan='" & dtInvoice.Rows.Count & "' align='right' valign='top' class='BorderRightSilver BorderTopSilver XXSmall'>")
                        Response.Write("<a class='questions' href='" & strAnchorDebitEntry & "'>" & IIf(dtDtl.Rows(j).Item("ReceivedTD") > 0, dtDtl.Rows(j).Item("CurrencyDescr") & " " & Format(dtDtl.Rows(j).Item("ReceivedTD"), "##,##0.00"), "&nbsp;") & "</a>")
                        Response.Write("&nbsp;</td>")
                    End If

                    ' Invoice No
                    Response.Write("<td nowrap align='left' valign='top' class='BorderRight" & IIf(blnDebitNoteRepeat, " BorderTop", " BorderTopSilver") & " XXSmall'>")
                    Response.Write("<a class='questions' href='" & strAnchorInvoiceEntry & "'>" & Trim(dtInvoice.Rows(intLoop).Item("InvNo")) & "</a>")
                    Response.Write("&nbsp;</td>")

                    ' Invoice Date
                    Response.Write("<td nowrap align='left' valign='top' class='BorderRight" & IIf(blnDebitNoteRepeat, " BorderTop", " BorderTopSilver") & " XXSmall'>")
                    Response.Write("<a class='questions' href='" & strAnchorInvoiceEntry & "'>" & CommonFxn.DateCheck.DateToString(dtInvoice.Rows(intLoop).Item("InvDt"), intDtFormat, True) & "</a>")
                    Response.Write("&nbsp;</td>")

                    ' Party
                    Response.Write("<td  align='left' valign='top' class='BorderRight" & IIf(blnDebitNoteRepeat, " BorderTop", " BorderTopSilver") & " XXSmall'>")
                    Response.Write("<a class='questions' href='" & strAnchorInvoiceEntry & "'>" & Trim(dtInvoice.Rows(intLoop).Item("Party")) & "</a>")
                    Response.Write("&nbsp;</td>")

                    ' Invoice Amount
                    Response.Write("<td nowrap  align='right' valign='top' class='BorderRight" & IIf(blnDebitNoteRepeat, " BorderTop", " BorderTopSilver") & " XXSmall'>")
                    Response.Write("<a class='questions' href='" & strAnchorInvoiceEntry & "'>" & dtInvoice.Rows(intLoop).Item("CurrencyDescr") & " " & Format(dtInvoice.Rows(intLoop).Item("InvAmount"), "##,##0.00") & "</a>")
                    Response.Write("&nbsp;</td>")

                    ' Commision Amount
                    Response.Write("<td nowrap align='right' valign='top' class='BorderRight" & IIf(blnDebitNoteRepeat, " BorderTop", " BorderTopSilver") & " XXSmall'>")
                    Response.Write("<a class='questions' href='" & strAnchorInvoiceEntry & "'>" & dtInvoice.Rows(intLoop).Item("CurrencyDescr") & " " & Format(dtInvoice.Rows(intLoop).Item("CommissionAmount"), "##,##0.00") & "</a>")
                    Response.Write("&nbsp;</td>")

                    ' DN Amount
                    Response.Write("<td nowrap align='right' valign='top' class='BorderRight" & IIf(blnDebitNoteRepeat, " BorderTop", " BorderTopSilver") & " XXSmall'>")
                    Response.Write("<a class='questions' href='" & strAnchorInvoiceEntry & "'>" & dtDtl.Rows(j).Item("CurrencyDescr") & " " & Format(dtInvoice.Rows(intLoop).Item("DNAmount"), "##,##0.00") & "</a>")
                    Response.Write("&nbsp;</td>")

                    ' LR
                    Response.Write("<td  align='left' valign='top' class='BorderRight" & IIf(blnDebitNoteRepeat, " BorderTop", " BorderTopSilver") & " XXSmall'>")
                    Response.Write("<a class='questions' href='" & strAnchorInvoiceEntry & "'>" & Trim(dtInvoice.Rows(intLoop).Item("LR")) & "</a>")
                    Response.Write("&nbsp;</td>")

                    ' BL/AWB No.
                    Response.Write("<td  align='left' valign='top' class='BorderRight" & IIf(blnDebitNoteRepeat, " BorderTop", " BorderTopSilver") & " XXSmall'>")
                    Response.Write("<a class='questions' href='" & strAnchorAWBEntry & "'>" & Trim(dtInvoice.Rows(intLoop).Item("AwbNo")) & "</a>")
                    Response.Write("&nbsp;</td>")

                    ' Date
                    Response.Write("<td nowrap  align='left' valign='top' class='BorderRight" & IIf(blnDebitNoteRepeat, " BorderTop", " BorderTopSilver") & " XXSmall'>")
                    Response.Write("<a class='questions' href='" & strAnchorAWBEntry & "'>" & CommonFxn.DateCheck.DateToString(dtInvoice.Rows(intLoop).Item("AWBDate"), intDtFormat, True) & "</a>")
                    Response.Write("&nbsp;</td>")

                    ' Container No.
                    Response.Write("<td  align='left' valign='top' class='BorderRight" & IIf(blnDebitNoteRepeat, " BorderTop", " BorderTopSilver") & " XXSmall'>")
                    Response.Write("<a class='questions' href='" & strAnchorVesselEntry & "'>" & Trim(dtInvoice.Rows(intLoop).Item("ContainerNo")) & "</a>")
                    Response.Write("&nbsp;</td>")

                    ' Vessel Name
                    Response.Write("<td  align='left' valign='top' class='BorderRight" & IIf(blnDebitNoteRepeat, " BorderTop", " BorderTopSilver") & " XXSmall'>")
                    Response.Write("<a class='questions' href='" & strAnchorVesselEntry & "'>" & Trim(dtInvoice.Rows(intLoop).Item("VesselDescr")) & "</a>")
                    Response.Write("&nbsp;</td>")

                    ' Vessel Date
                    strValue = ""
                    If Not IsDBNull(dtInvoice.Rows(intLoop).Item("ActETD")) Then
                        strValue = CommonFxn.DateCheck.DateToString(dtInvoice.Rows(intLoop).Item("ActETD"), intDtFormat, True)
                    ElseIf Not IsDBNull(dtInvoice.Rows(intLoop).Item("ActETD")) Then
                        strValue = "" & CommonFxn.DateCheck.DateToString(dtInvoice.Rows(intLoop).Item("ETD"), intDtFormat, True) & "<sup class='ErrorMessage'>*</sup>"
                    End If
                    Response.Write("<td nowrap align='left' valign='top' class='BorderRightSilver" & IIf(blnDebitNoteRepeat, " BorderTop", " BorderTopSilver") & " XXSmall'>")
                    Response.Write("<a class='questions' href='" & strAnchorVesselEntry & "'>" & Trim(strValue) & "</a>")
                    Response.Write("&nbsp;</td>")

                    ' Remove Checkbox
                    If Not blnDebitNoteRepeat Then
                        If (blnApprove Or blnDelete) Then
                            Response.Write("<td nowrap rowspan='" & dtInvoice.Rows.Count & "' align='center' valign='top' class='BorderRightSilver BorderTopSilver XXSmall'>")
                            Response.Write("<input type='checkbox' id='chkRemAdd_" & j & "' name='chkRemAdd_" & j & "' value='" & dtDtl.Rows(j).Item("pRowID") & "' />")
                            Response.Write("</td>")
                        End If
                    End If

                    strDebitRowID = Trim(dtDtl.Rows(j).Item("pRowID"))
                    If Trim(dtDtl.Rows(j).Item("Status")) > 0 Then intRework += 1
                Next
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

            Response.Write("<input type='button' id='btnDownload' name='btnDownload' value='Download Port wise Report' class='InputButtonBorder XXSmall' style='width:160px;height: 20px' onclick='javascript:BulkAction(90," & Chr(34) & "Donwload Port Wise Report" & Chr(34) & ");' />&nbsp;")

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
                    strQry = POFxn.RemoveDebitNote(arrCheck(i))
                ElseIf iAction = 20 Or iAction = 0 Or iAction = 50 Or iAction = 65 Then
                    strQry = POFxn.SaveDebitNoteStatus(arrCheck(i), iAction)
                End If

                strRemoveStatus &= IIf(strRemoveStatus <> "", "|", "") _
                   & IIf(Trim(strQry) <> "", 0, 1) & "`" & FrontObject.removeZeros(arrCheck(i), 3)


            Next
            dtDtl = FillData()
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
            sbScript.Append(" InitJS('DEBITNOTENAV', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)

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

            sbScript.Append("   if(iAction == 90) {" & vbNewLine)
            sbScript.Append("       var arr = str.split('~'); " & vbNewLine)
            sbScript.Append("       for( i = 0; i < arr.length; i++) {" & vbNewLine)
            sbScript.Append("           window.open('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Reports/ReportViewer.aspx?OptionID=" & strOptionID & "&ParamInfo=' + arr[i] + '" & "&OpenMode=1&rptType=DNSHEET_PORTWISE')")
            sbScript.Append("       }" & vbNewLine)
            sbScript.Append("       return; " & vbNewLine)
            sbScript.Append("   } " & vbNewLine)

            sbScript.Append("   SetValueByID('hdBulkActionType', '', iAction);" & vbNewLine)
            sbScript.Append("   SetValueByID('hdBulkActionParameter', '', str);" & vbNewLine)
            sbScript.Append("   SetAttributeByID('" & btnBulkUpdate.ClientID & "', '', 'click', '');" & vbNewLine)
            sbScript.Append("   return;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            sbScript.Append(" function CallEntry()" & vbNewLine)
            sbScript.Append("       {" & vbNewLine)
            sbScript.Append("       if(IsBlank(GetValueByID('txtAssoName'))) return;" & vbNewLine)
            sbScript.Append("           SetValueByID('txtAssoName','','');" & vbNewLine)

            'sbScript.Append("           var strTempStr=GetObjectByID('hdAssoID').value.split('|');" & vbNewLine)
            sbScript.Append("           var strTempStr=GetValueByID('hdAssoID').split('|');" & vbNewLine)
            sbScript.Append("       if (strTempStr.length > 1)  " & vbNewLine)
            sbScript.Append("        javascript:jsCallMasterForm(" & Chr(34) & "DEBITNOTE_ENTRY" & Chr(34) & "," & Chr(34) & Chr(34) & "," & "strTempStr[0]" & "," & "strTempStr[1]" & "," & "strTempStr[2]" & "," & Chr(34) & strOptionID & Chr(34) & ")" & vbNewLine)

            sbScript.Append("       return;" & vbNewLine)
            sbScript.Append("       }" & vbNewLine)
            ' ----------------------------------------------------------------------
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
    End Class

End Namespace