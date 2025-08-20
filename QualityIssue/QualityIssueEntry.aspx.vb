Namespace BuyerEaseBH

    Partial Class QualityIssueEntry
        Inherits System.Web.UI.Page

        Public DataSet As DataSet
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public dtHdr, dtTeamDtl, dtItemDtl, dtPODtl, dtCommentDtl, dtFormConfig As DataTable
        Public dr(), Ndr As DataRow
        Public strOptionID, strQIHdrID, strRemoveStatus, strQry, strAuditLog, strItemString, sStakeHolderIDs, sNewStakeHolderIDs As String
        Public intDtFormat, intMode, intCloseMe, intStatus As Integer
        Public blnCanEdit, blnCanApprove, blnCanDelete, blnRefresh As Boolean
        Dim intExShowNoShow As FrontCommon.FormContentShow

        Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
            Ajax.Utility.RegisterTypeForAjax(GetType(QualityIssueEntry))

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)
            '------------------------------------------------------------------

            strOptionID = Trim(Request("OptionID"))
            strQIHdrID = Trim(Request("QIHdrID"))
            If Trim(Request("hdQIHdrID")) <> "" Then strQIHdrID = Trim(Request("hdQIHdrID"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("DateFormat")) = 2, 2, 1)

            If Not LoadDataTables(True) Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))

            Me.Title = "Quality Issue" & IIf(Trim(strQIHdrID) <> "", " - No. " & FrontObject.removeZeros(strQIHdrID, 3), "")
            ErrorCode2Msg("")
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            dtFormConfig = FrontObject.GetFormConfig("QUALITYISSUEENTRY")
            BuildClientSideScript()
        End Sub
        Private Sub ErrorCode2Msg(ByVal str0ErrCode As String)
            '' lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub

#Region " Form Config - Collapsible Pabel "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function SaveFormConfig(ByVal str0FormID As String, ByVal str0ContectID As String, ByVal int0ShowNoShow As Int16) As Integer
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            FrontObject.SaveFormConfig(str0FormID, str0ContectID, int0ShowNoShow)
            SaveFormConfig = FrontObject.GetFormConfigHiddenCount(str0FormID)
        End Function
#End Region

#Region " Form Level "
        Public Sub DisplayData()
            '' ========== Top - Title, Caption, Comments ==============================================================
            Response.Write("<table cellpadding='0' cellspacing='0' width='100%' border='0'>")

            '' ----- Form Title, Exit Button -----------------------------------------------------
            Response.Write("<tr class='GroupHead' height='26'>")
            Response.Write("<td nowrap colspan='" & IIf(Trim(strQIHdrID) <> "" AndAlso Not IsNothing(dtCommentDtl), "6", "4") & "' align='left'>")
            Response.Write("<a id='Top' class='GroupHead'>&nbsp;" & Me.Title & "</a>&nbsp;</td>")
            Response.Write("<td nowrap align='right' colspan='2'>")
            Response.Write("<input type='button' id='btnbck' name='btnbck' value='Exit' class='InputTopButton' style='width: 60px; height: 20px' onclick='javascript:CloseME()' />")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            '' -----------------------------------------------------------------------------------

            '' ----- Error Message, Buttons, Comments --------------------------------------------
            Response.Write("<tr height='26'>")

            '' Error Message
            Response.Write("<td width='50%' colspan='4' align='left' valign='middle' class='GroupBorderLeft'>")
            Response.Write("&nbsp;<span id='spnErrorMsg' name='spnErrorMsg' class='ErrorMessage Bold'></span>")
            Response.Write("</td>")

            '' Buttons
            Response.Write("<td nowrap width='25%' colspan='2' align='right' valign='middle' class='GroupBorderRight'>&nbsp;")
            If intMode > 0 Then Response.Write("<input type='button' id='btnSaveJS' name='btnSaveJS' value='Update' onclick='callSubmit(0)' class='InputButtonBorder XXSmall' style='width: 60px; height: 20px' />")
            If Trim(strQIHdrID) <> "" Then
                If intStatus = 0 AndAlso blnCanApprove Then Response.Write("<input type='button' id='btnCloseJS' name='btnCloseJS' value='Close...' onclick='callSubmit(9)' class='InputButtonBorder XXSmall' style='width: 60px; height: 20px; margin-right: 4px;' />")
                If intStatus <> 0 AndAlso blnCanApprove Then Response.Write("<input type='button' id='btnReworkJS' name='btnReworkJS' value='Rework' onclick='callSubmit(1)' class='InputButtonBorder XXSmall' style='width: 60px; height: 20px; margin-right: 4px;' />")
                If intStatus = 0 AndAlso blnCanDelete Then Response.Write("<input type='button' id='btnDeleteJS' name='btnDeleteJS' value='Delete' onclick='callSubmit(7)' class='InputButtonBorder XXSmall' style='width: 60px; height: 20px; margin-right: 4px;' />")
            End If
            Response.Write("</td>")

            '' Comments
            If Trim(strQIHdrID) <> "" AndAlso Not IsNothing(dtCommentDtl) Then
                Response.Write("<td nowrap width='25%' colspan='2' rowspan='4' align='left' valign='top' class='GroupBorderRight'>")
                CommentDetails_DisplayData()
                Response.Write("</td>")
            End If
            Response.Write("</tr>")
            '' -----------------------------------------------------------------------------------

            '' ----- Header ----------------------------------------------------------------------
            Response.Write("<tr height='26'>")
            Response.Write("<td width='75%' colspan='6' align='left' valign='top' class='GroupBorderLeft GroupBorderRight'>")
            Header_DisplayData()
            Response.Write("</td>")
            Response.Write("</tr>")
            '' -----------------------------------------------------------------------------------

            '' ----- Details ---------------------------------------------------------------------
            If Trim(strQIHdrID) <> "" Then
                Response.Write("<tr height='26' class='silver'>")
                Response.Write("<td width='25%' colspan='2' align='left' valign='top' class='GroupBorderLeft BorderTopSilver BorderRightSilver'>")
                TeamDetails_DisplayData()
                Response.Write("</td>")
                Response.Write("<td width='25%' colspan='2' align='left' valign='top' class='BorderTopSilver BorderRightSilver'>")
                ItemDetails_DisplayData()
                Response.Write("</td>")
                Response.Write("<td width='25%' colspan='2' align='left' valign='top' class='BorderTopSilver GroupBorderRight'>")
                PODetails_DisplayData()
                Response.Write("</td>")
                Response.Write("</tr>")
            End If
            '' -----------------------------------------------------------------------------------

            '' ----- Remarks ---------------------------------------------------------------------
            Response.Write("<tr height='26'>")
            Response.Write("<td width='75%' colspan='6' align='left' valign='top' class='GroupBorderLeft GroupBorderRight'>")
            Header_DisplayRemarks()
            Response.Write("</td>")
            Response.Write("</tr>")
            '' -----------------------------------------------------------------------------------

            '' ----- Footer ----------------------------------------------------------------------
            Response.Write("<tr height='26'>")
            Response.Write("<td width='75%' colspan='" & IIf(Trim(strQIHdrID) <> "" AndAlso Not IsNothing(dtCommentDtl), "6", "4") & "' align='left' valign='middle' class='GroupBorderLeft BorderPageBottom silver XXSmall Italic'>")
            Response.Write("&nbsp;" & strAuditLog & "&nbsp;</td>")
            Response.Write("</td>")
            Response.Write("<td width='25%' colspan='2' align='right' valign='middle' class='GroupBorderRight BorderPageBottom silver XXSmall Italic'>")
            Response.Write("All dates are in " & IIf(intDtFormat = 2, "MM/dd/yyyy", "dd/MM/yyyy") & " Format&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")
            '' -----------------------------------------------------------------------------------

            Response.Write("</table>")
            '' ========================================================================================================

            Response.Write("<input type='hidden' id='hdQIHdrID' name='hdQIHdrID' value='" & Trim(strQIHdrID) & "' />")
            Response.Write("<input type='hidden' id='hdGetValues' name='hdGetValues'/>")
            Response.Write("<input type='hidden' id='hdActionType' name='hdActionType'/>")
            Response.Write("<input type='hidden' id='hdResolutionReason' name='hdResolutionReason' value='' />")
        End Sub
        Protected Sub btnSubmit_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSubmit.ServerClick
            Dim iAction As Integer
            Dim sValue, sValue2, aVal() As String

            iAction = Val(Request("hdActionType"))
            sValue2 = Trim(Request("hdResolutionReason"))
            ' -- Validate ------------------------------------------------------------------
            If iAction > 0 Then
                If Trim(strQIHdrID) = "" Then Exit Sub
            End If
            ' ------------------------------------------------------------------------------

            ' -- Delete Quality Issue ------------------------------------------------------
            If iAction = 7 Then
                sValue = POFxn.RemoveQualityIssue(Trim(strQIHdrID))
                If Trim(sValue) = "" Then
                    intCloseMe = 1 : blnRefresh = True
                Else : ErrorCode2Msg(sValue)
                End If
                Exit Sub
            End If
            ' ------------------------------------------------------------------------------

            ' -- Save Data -----------------------------------------------------------------
            If iAction = 0 Or iAction = 9 Then
                If Not Header_SaveData() Then Exit Sub
            End If
            ' ------------------------------------------------------------------------------

            ' -- Change Status -------------------------------------------------------------
            If iAction = 1 Or iAction = 9 Then
                sValue = POFxn.SaveQualityIssueStatus(Trim(strQIHdrID), IIf(iAction = 9, 65, 0), sValue2)
                If Trim(sValue) <> "" Then
                    ErrorCode2Msg(sValue) : Exit Sub
                End If
            End If
            ' ------------------------------------------------------------------------------

            ' -- Send Intimation -----------------------------------------------------------
            If Val(dtHdr.Rows(0).Item("SendIntimation")) > 0 Then
                If iAction = 9 Then
                    aVal = sValue2.Split("|")
                    sValue2 = "" : If aVal.Length > 1 Then sValue2 = Trim(aVal(1))
                    SendIntimationViaEmail(9, Trim(sStakeHolderIDs) & "|" & Trim(sNewStakeHolderIDs), sValue2)
                ElseIf iAction = 0 Then
                    SendIntimationViaEmail(IIf(Trim(sStakeHolderIDs) = "", 1, 0), Trim(sNewStakeHolderIDs), "")
                End If
            End If
            ' ------------------------------------------------------------------------------

            LoadDataTables(True)
            blnRefresh = True
        End Sub
#End Region

#Region " Quality Issue Header "
        Private Function LoadDataTables(ByVal bLoadAll As Boolean) As Boolean

            ' ===== Load Quality Issue Header =============================================================
            '' -------Build Query -----------------------------------------------
            strQry = " Select Hdr.pRowID, Hdr.QualityIssueNo, Hdr.QualityIssueDt, Hdr.QualityReceiptDt, Hdr.IssueDescr, Hdr.SendIntimation, Hdr.Remarks, " & _
                " ISNULL(Hdr.QualityIssueNatureID, '') as QualityIssueNatureID, " & _
                " ISNULL(Hdr.VendorID, '') as VendorID, ISNULL(Ven.DisplayName, '') as Vendor, ISNULL(Ven.AssociateTypeID,'') as VendorTypeID, " & _
                " VendorAbbrv = (CASE WHEN ISNULL(Ven.Abbrv,'') <> '' Then ISNULL(Ven.Abbrv,'') ELSE ISNULL(Ven.DisplayName,'') END), " & _
                " ISNULL(Hdr.CustomerID,'') as CustomerID, ISNULL(Asso.DisplayName, '') as Customer, ISNULL(Asso.AssociateTypeID,'') as CustomerTypeID, " & _
                " CustomerAbbrv = (CASE WHEN ISNULL(Asso.Abbrv,'') <> '' Then ISNULL(Asso.Abbrv,'') ELSE ISNULL(Asso.DisplayName,'') END), " & _
                " ISNULL(Hdr.BuyerID, '') as BuyerID, ISNULL(Hdr.DepartmentID, '') as DepartmentID, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ", Hdr.recAddDt) recAddDt, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ", Hdr.recDt) recDt," & _
                " Hdr.recUser, ISNULL(um.UserName,'') As recUserName, Hdr.recAddUser, ISNULL(UMAdd.UserName,'') As recAddUserName, " & _
                " Hdr.Status, Hdr.StatusDate As ResolutionDate, " & _
                " ResolutionReason = (Case When ISNULL(Hdr.StatusCancelID,'') <> '' Then ISNULL(GenMst.MainDescr,'') Else ISNULL(Hdr.StatusCancelDescr,'') End), " & _
                " TeamMode = [dbo].[GetQualityIssueTeamMode] (Hdr.pRowID, '" & CommonFxn.User.ID & "'), " & _
                " EnclCount = (Select Count(*) from Enclosures e1 Where e1.ContextType = '69' And e1.ContextID = Hdr.pRowID) " & _
                " From QualityIssueHdr Hdr " & _
                " Left Join AssoHeader Asso On Asso.pRowID = Hdr.CustomerID " & _
                " Left Join AssoHeader Ven On Ven.pRowID = Hdr.VendorID " & _
                " Left Join UserMaster um On um.pUserID = Hdr.recUser " & _
                " Left join UserMaster UMAdd on UMAdd.pUserID = Hdr.recAddUser " & _
                " Left Join GenMst on Hdr.StatusCancelID = GenMst.pGenRowID " & _
                " Where Hdr.pRowID = '" & Trim(strQIHdrID) & "' "
            If CommonFxn.User.ContactType = 1 Then          ' Customer
                strQry &= " And Hdr.CustomerID = '" & CommonFxn.User.ContactID & "' "
                'If Trim(CommonFxn.User.AssoContactID) <> "" Then strQry &= " And Hdr.BuyerID = '" & Trim(CommonFxn.User.AssoContactID) & "' "
            ElseIf CommonFxn.User.ContactType = 2 Then      ' Vendor
                strQry &= " And Hdr.VendorID = '" & CommonFxn.User.ContactID & "' "
            End If
            '' ------------------------------------------------------------------
            DataSet = CommonFxn.GetData(strQry)
            dtHdr = DataSet.Tables(0)
            If Not bLoadAll Then Return True
            ' =============================================================================================

            If dtHdr.Rows.Count = 0 Then
                intMode = 1
                strQIHdrID = ""
                Ndr = dtHdr.NewRow()
                Ndr.Item("pRowID") = ""
                Ndr.Item("QualityIssueNo") = ""
                Ndr.Item("QualityIssueDt") = DateTime.Now
                Ndr.Item("QualityReceiptDt") = DateTime.Now
                Ndr.Item("IssueDescr") = ""
                Ndr.Item("SendIntimation") = 1
                Ndr.Item("Remarks") = ""

                Ndr.Item("QualityIssueNatureID") = ""

                Ndr.Item("VendorID") = ""
                Ndr.Item("Vendor") = ""
                Ndr.Item("VendorTypeID") = "02"

                Ndr.Item("CustomerID") = ""
                Ndr.Item("Customer") = ""
                Ndr.Item("CustomerTypeID") = "01"
                Ndr.Item("BuyerID") = ""
                Ndr.Item("DepartmentID") = ""

                Ndr.Item("recAddUser") = CommonFxn.User.ID : Ndr.Item("recAddUserName") = CommonFxn.User.Name
                Ndr.Item("recUser") = CommonFxn.User.ID : Ndr.Item("recUserName") = CommonFxn.User.Name

                Ndr.Item("Status") = 0
                Ndr.Item("TeamMode") = "00"
                '' Ndr.Item("ResolutionDate") = DBNull.Value
                Ndr.Item("ResolutionReason") = ""
                Ndr.Item("EnclCount") = 0

                dtHdr.Rows.Add(Ndr)
                If CommonFxn.User.ContactType = 1 Then      ' Customer
                    dtHdr.Rows(0).Item("CustomerID") = Trim(CommonFxn.User.ContactID)
                    dtHdr.Rows(0).Item("Customer") = Trim(CommonFxn.User.ContactName)
                ElseIf CommonFxn.User.ContactType = 2 Then  ' Vendor
                    dtHdr.Rows(0).Item("VendorID") = Trim(CommonFxn.User.ContactID)
                    dtHdr.Rows(0).Item("Vendor") = Trim(CommonFxn.User.ContactName)
                End If
            Else
                strQIHdrID = Trim(dtHdr.Rows(0).Item("pRowID"))
                '----- Audit Log --------------------------------------------------
                strAuditLog = "Created on " & Format(dtHdr.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
                If dtHdr.Rows(0).Item("recAddDt") < dtHdr.Rows(0).Item("recDt") Then
                    strAuditLog &= ", last modified on " & Format(dtHdr.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
                End If
                strAuditLog &= " by " & Trim(dtHdr.Rows(0).Item("recUserName"))
                '------------------------------------------------------------------
            End If

            '' ----- Check Mode -------------------------------------------------
            intStatus = Val(Trim(dtHdr.Rows(0)("Status")))
            blnCanEdit = False : blnCanApprove = False : blnCanDelete = False
            If intMode = 1 Then
                If Not CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001") Then Return False
            Else
                blnCanApprove = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020")
                If blnCanApprove Then blnCanEdit = True : blnCanDelete = True
                If Not blnCanEdit Then blnCanEdit = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011")
                If Not blnCanDelete Then blnCanDelete = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")
                intMode = IIf(intStatus = 0 AndAlso blnCanEdit, 2, 0)
                If Not blnCanEdit AndAlso Not blnCanDelete AndAlso Val(dtHdr.Rows(0).Item("TeamMode")) < 0 Then Return False
            End If
            '' ------------------------------------------------------------------

            ' ===== Load Quality Issue Details ============================================================
            TeamDetails_LoadData()
            ItemDetails_LoadData()
            PODetails_LoadData()
            CommentDetails_LoadData()
            ' =============================================================================================

            Return True
        End Function

        Public Sub Header_DisplayData()

            Response.Write("<table cellpadding='1' cellspacing='0' width='100%' border='0'>")

            ' ----- Customer, Department, Issue Ref No. --------------------------------------
            Response.Write("<tr>")

            '' Customer
            Response.Write("<td nowrap width='2%' valign='middle' class='BorderRight BorderTop questext2'>")
            Response.Write("&nbsp;" & IIf(Val(dtHdr.Rows(0).Item("CustomerTypeID")) = 91, "Company", "Customer") & "")
            If Trim(strQIHdrID) = "" Then Response.Write("&nbsp;<sup class='ErrorMessage'>*</sup>")
            Response.Write("&nbsp;</td>")
            Response.Write("<td " & IIf(Trim(strQIHdrID) <> "", "width='37%' colspan='1'", "width='77%' colspan='4'") & " valign='middle' class='BorderTop questext2'>")
            If Trim(strQIHdrID) <> "" Then
                Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & IIf(Val(dtHdr.Rows(0).Item("CustomerTypeID")) = 91, "COENTRY", "CUS") & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("CustomerID") & Chr(34) & ")' class='questions Bold'>" & Trim(dtHdr.Rows(0).Item("Customer")) & "&nbsp;</a>")
            Else
                Response.Write("<input type='text' readonly id='txtCustomer' name='txtCustomer' value='" & Replace(Trim(dtHdr.Rows(0).Item("Customer")), "'", "&#39;") & "' class='InputNoBorder questext2 Bold' style='width:96%' />")
            End If
            Response.Write("<input type='hidden' id='hdCustomerID' name='hdCustomerID' value='" & Trim(dtHdr.Rows(0).Item("CustomerID")) & "' >")
            Response.Write("</td>")
            Response.Write("<td width='1%' valign='middle' class='BorderRight BorderTop questext2'>")
            If Trim(strQIHdrID) = "" And intMode > 0 And CommonFxn.User.ContactType <> 1 Then
                Response.Write("<img style='cursor: pointer' onclick='jsOpenHelp(""792"", ""txtCustomer"", ""hdCustomerID"")' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' name='imgHelpCustomerID' id='imgHelpCustomerID' TabIndex='25' />")
            Else : Response.Write("&nbsp;")
            End If
            Response.Write("</td>")

            '' Department
            If Trim(strQIHdrID) <> "" Then
                Response.Write("<td nowrap width='2%' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;Department&nbsp;</td>")
                Response.Write("<td width='38%' colspan='2' valign='middle' class='BorderRight BorderTop questext2'>")
                Response.Write(FrontObject.FillHTMLComboCustomerDepartment("cboDepartment", Trim(dtHdr.Rows(0).Item("CustomerID")), Trim(dtHdr.Rows(0).Item("DepartmentID")), intMode > 0, "", "[Not Selected]"))
                Response.Write("</td>")
            End If

            '' Issue Ref No.
            Response.Write("<td nowrap width='2%' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;Ref No.&nbsp;</td>")
            Response.Write("<td width='18%' colspan='2' valign='middle' class='BorderRight BorderTop questext2'>")
            Response.Write("<input type='text' id='txtQualityIssueNo' name='txtQualityIssueNo' maxlength='50' " _
                           & " value='" & Trim(dtHdr.Rows(0).Item("QualityIssueNo")) & "' " _
                           & " " & IIf(intMode > 0, "", " readonly ") & " " _
                           & " class='InputNoBorder questext2' style='width:99%' />")
            Response.Write("</td>")

            Response.Write("</tr>")
            ' --------------------------------------------------------------------------------

            ' ----- Vendor, Buyer, & Notified ON ---------------------------------------------
            Response.Write("<tr>")

            '' Vendor
            Response.Write("<td nowrap width='2%' valign='middle' class='BorderRight BorderTop questext2'>")
            Response.Write("&nbsp;" & IIf(Val(dtHdr.Rows(0).Item("VendorTypeID")) = 91, "Company", "Vendor") & "")
            If Trim(strQIHdrID) = "" Then Response.Write("&nbsp;<sup class='ErrorMessage'>*</sup>")
            Response.Write("&nbsp;</td>")
            Response.Write("<td " & IIf(Trim(strQIHdrID) <> "", "width='37%' colspan='1'", "width='77%' colspan='4'") & " valign='middle' class='BorderTop questext2'>")
            If Trim(strQIHdrID) <> "" Then
                Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & IIf(Val(dtHdr.Rows(0).Item("VendorTypeID")) = 91, "COENTRY", "VEN") & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("VendorID") & Chr(34) & ")' class='questions Bold'>" & dtHdr.Rows(0).Item("Vendor") & "&nbsp;</a>")
            Else
                Response.Write("<input type='text' readonly id='txtVendor' name='txtVendor' value='" & Replace(Trim(dtHdr.Rows(0).Item("Vendor")), "'", "&#39;") & "' class='InputNoBorder questext2 Bold' style='width:96%' />")
            End If
            Response.Write("<input type='hidden' id='hdVendorID' name='hdVendorID' value='" & Trim(dtHdr.Rows(0).Item("VendorID")) & "' >")
            Response.Write("</td>")
            Response.Write("<td width='1%' valign='middle' class='BorderRight BorderTop questext2'>")
            If Trim(strQIHdrID) = "" And intMode > 0 And CommonFxn.User.ContactType <> 1 Then
                Response.Write("<img style='cursor: pointer' onclick='jsOpenHelp(""790"", ""txtVendor"", ""hdVendorID"")' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' name='imgHelpVendorID' id='imgHelpVendorID' TabIndex='25' />")
            Else : Response.Write("&nbsp;")
            End If
            Response.Write("</td>")

            '' Buyer
            If Trim(strQIHdrID) <> "" Then
                Response.Write("<td nowrap width='2%' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;Buyer&nbsp;</td>")
                Response.Write("<td width='38%' colspan='2' valign='middle' class='BorderRight BorderTop questext2'>")
                Response.Write(FrontObject.FillHTMLComboAssociateContact("cboBuyer", "01", Trim(dtHdr.Rows(0).Item("CustomerID")), Trim(dtHdr.Rows(0).Item("BuyerID")), intMode > 0, "", "[Not Selected]", Trim(dtHdr.Rows(0).Item("BuyerID"))))
                Response.Write("</td>")
            End If

            '' Notified ON
            Response.Write("<td nowrap width='2%' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;Notified On&nbsp;</td>")
            Response.Write("<td width='18%' colspan='2' valign='middle' class='BorderRight BorderTop questext2'>")
            Response.Write(FrontObject.GetC1DateTextHTML("txtQualityIssueDt", "hdQualityIssueDt", _
                                                         CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("QualityIssueDt")), , _
                                                         intMode > 0, True, , , , , , , ))
            Response.Write("</td>")

            Response.Write("</tr>")
            ' --------------------------------------------------------------------------------

            ' ----- Issue Description, Received ON -----------------------------------------
            Response.Write("<tr>")

            '' Issue Description
            Response.Write("<td nowrap width='2%' rowspan='3' valign='top' class='BorderRight BorderTop questext2'>")
            Response.Write("&nbsp;Particulars&nbsp;<sup class='ErrorMessage'>*</sup>&nbsp;</td>")
            Response.Write("<td width='78%' colspan='5' rowspan='3' valign='top' class='BorderRight BorderTop questext2'>")
            Response.Write("<textarea id='txtIssueDescr' name = 'txtIssueDescr' " & IIf(intMode > 0, "", " readonly ") & " " _
                & " rows='4' class='InputNoBorder questext2' style='width:99%'>" & Trim(dtHdr.Rows(0).Item("IssueDescr")) & "</textarea>")
            Response.Write("</td>")

            '' Received ON
            Response.Write("<td nowrap width='2%' valign='top' class='BorderRight BorderTop questext2'>&nbsp;Received On&nbsp;</td>")
            Response.Write("<td width='18%' colspan='2' valign='top' class='BorderRight BorderTop questext2'>")
            Response.Write(FrontObject.GetC1DateTextHTML("txtQualityReceiptDt", "hdQualityReceiptDt", _
                                                         CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("QualityReceiptDt")), , _
                                                         intMode > 0, True, , , , , , , ))
            Response.Write("</td>")

            Response.Write("</tr>")
            ' --------------------------------------------------------------------------------

            ' ----- Issue Description, Nature ----------------------------------------------
            Response.Write("<tr>")

            '' Nature
            Response.Write("<td nowrap width='2%' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;Nature&nbsp;</td>")
            Response.Write("<td width='18%' colspan='2' valign='middle' class='BorderRight BorderTop questext2'>")
            Response.Write(FrontObject.FillHTMLComboGenDef("cboQualityIssueNature", "565", Trim(dtHdr.Rows(0).Item("QualityIssueNatureID")), intMode > 0, "", "MainDescr + Case Abbrv When '' Then '' Else ' ('+ Abbrv +')' End", "", "[Not Defined]", "", "98%"))
            Response.Write("</td>")

            Response.Write("</tr>")
            ' --------------------------------------------------------------------------------

            ' ----- Issue Description, Status ----------------------------------------------
            Response.Write("<tr>")

            '' Status
            Response.Write("<td nowrap width='20%' colspan='2' valign='middle' class='BorderRight BorderTop questext2'>")
            Response.Write("<input type='checkbox' name='chkSendIntimation' id='chkSendIntimation' value='1' " _
                & " " & IIf(Val(dtHdr.Rows(0).Item("SendIntimation")) > 0, " checked ", "") & " " _
                & " " & IIf(intMode > 0, "", " disabled ") & " />&nbsp;")
            If intMode > 0 Then Response.Write("<a class='questext' href='javascript:SetCheckBoxByID(" & Chr(34) & "chkSendIntimation" & Chr(34) & "," & Chr(34) & "" & Chr(34) & ",true)'>")
            Response.Write("Send Intimation via Mail</a>")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            ' --------------------------------------------------------------------------------

            ' ----- Issue Status -------------------------------------------------------------
            If intStatus = 65 Then
                Response.Write("<tr>")
                Response.Write("<td nowrap width='2%' valign='middle' class='BorderRight BorderTop ErrorMessage Bold'>&nbsp;Closed&nbsp;</td>")
                Response.Write("<td width='78%' colspan='5' valign='middle' class='BorderRight BorderTop questext2'>")
                Response.Write("" & Trim(dtHdr.Rows(0).Item("ResolutionReason")) & "&nbsp;</td>")

                Response.Write("<td nowrap width='2%' valign='top' class='BorderRight BorderTop questext2'>&nbsp;Closed On&nbsp;</td>")
                Response.Write("<td width='18%' colspan='2' valign='top' class='BorderRight BorderTop questext2'>")
                Response.Write("" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ResolutionDate")) & "&nbsp;</td>")
                Response.Write("</tr>")
            End If
            ' --------------------------------------------------------------------------------

            ' ----- Yellow Band --------------------------------------------------------------
            If Trim(strQIHdrID) <> "" Then
                Response.Write("<tr bgcolor='lightyellow'><td align='center' valign='middle' colspan='8' class='BorderTop'>")
                Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "ENCLOSURES" & Chr(34) & "," & Chr(34) & Trim(strQIHdrID) & Chr(34) & "," & Chr(34) & "69" & Chr(34) & "," & Chr(34) & FrontObject.removeZeros(dtHdr.Rows(0).Item("pRowID"), 3) & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & ")' class='questext" & IIf(Format(dtHdr.Rows(0).Item("EnclCount"), "0") > 0, " Bold", "") & "'>")
                Response.Write("" & Format(dtHdr.Rows(0).Item("EnclCount"), "0") & " Enclosure(s)</a>")

                Response.Write("<span id='ancRestoreFormContent' name='ancRestoreFormContent' " _
                    & " style='visibility: " & IIf(dtFormConfig.Select("ShowNoShow=0 And IsApplicable>0").Length > 0, "", "hidden") & "' " _
                    & " class='questext2 XXSmall'>&nbsp;|&nbsp;")
                Response.Write("<a href='javascript:RestoreFormContent()' class='questext XXSmall'>Restore Hidden Components</a></span>")
                Response.Write("<input type='hidden' id='hdRestoreFormContentPostAction' name='hdRestoreFormContentPostAction' value='' />")
                Response.Write("<input type='button' id='btnRestoreFormContentPostAction' name='btnRestoreFormContentPostAction' value='' onclick='javascript:RestoreFormContentPostAction()' style='display:none' />")
                Response.Write("</td></tr>")
                '' Response.Write("<tr><td colspan='8' class='FourPX'>&nbsp;</td></tr>")

            End If
            ' --------------------------------------------------------------------------------
            Response.Write("</table>")

        End Sub
        Public Sub Header_DisplayRemarks()
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "QIRemarks")
            '================= Remarks =============================================================
            Response.Write("<table id='exHdrQIRemarks' name='exHdrQIRemarks' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "QIRemarks" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " id='exImgQIRemarks' name='exImgQIRemarks' />")
            Response.Write("</td>")
            Response.Write("<td nowrap  colspan='4' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='Remarks' name='Remarks' class='questext Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "QIRemarks" & Chr(34) & ")'>Remarks</a>")
            Response.Write("</td>")
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver BorderRightSilver'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")

            Response.Write("<tr id='exQIRemarks' name='exQIRemarks' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' width='100%' nowrap align='Left' valign='middle' class='BorderLeftSilver BorderRightSilver'>")
            Response.Write("<textarea id='txtRemark' name='txtRemark' " & IIf(intMode > 0 AndAlso intStatus <> 65, "", " readonly ") & " " _
                & " onblur='javascript:CheckTextAreaLength(this,500)' name='txtRemark' rows='4' cols='88' style='width:99%;resize:none;border:1pt solid silver;'>" & dtHdr.Rows(0).Item("Remarks") & "</textarea>")
            Response.Write("</td>")
            Response.Write("</tr>")
            ''Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
            '================= End - Remarks =======================================================
        End Sub
        Protected Function Header_BuildClientSideScript() As String
            Dim strSomeScript As String

            strSomeScript = ""

            ' ---- Call Submit -----------------------------------------------------------------------------
            strSomeScript &= "function callSubmit(iAction){ " & vbNewLine
            strSomeScript &= "   var sAction = '';" & vbNewLine
            strSomeScript &= "   if(iAction == 7) sAction = 'Delete';" & vbNewLine
            strSomeScript &= "   else if(iAction == 1) sAction = 'Rework';" & vbNewLine

            strSomeScript &= "   // ------ Validate ---------------------------------- " & vbNewLine
            If Trim(strQIHdrID) = "" Then
                strSomeScript &= "   if(IsBlank(GetValueByID('txtCustomer'))) {" & vbNewLine
                strSomeScript &= "       alert('Please specify Customer!');" & vbNewLine
                strSomeScript &= "       SetAttributeByID('txtCustomer', '', 'focus', '');" & vbNewLine
                strSomeScript &= "       return false;" & vbNewLine
                strSomeScript &= "   }" & vbNewLine

                strSomeScript &= "   if(IsBlank(GetValueByID('txtVendor'))) {" & vbNewLine
                strSomeScript &= "       alert('Please specify Supplier!');" & vbNewLine
                strSomeScript &= "       SetAttributeByID('txtVendor', '', 'focus', '');" & vbNewLine
                strSomeScript &= "       return false;" & vbNewLine
                strSomeScript &= "   }" & vbNewLine
            End If

            strSomeScript &= "   if(IsBlank(GetValueByID('txtIssueDescr'))) {" & vbNewLine
            strSomeScript &= "       alert('Please specify Quality Issue Particulars!');" & vbNewLine
            strSomeScript &= "       SetAttributeByID('txtIssueDescr', '', 'focus', '');" & vbNewLine
            strSomeScript &= "       return false;" & vbNewLine
            strSomeScript &= "   }" & vbNewLine
            strSomeScript &= "   // ------ End - Validate ---------------------------- " & vbNewLine

            strSomeScript &= "   // ------ Fetch Details to Save --------------------- " & vbNewLine
            If intMode > 0 AndAlso Trim(strQIHdrID) <> "" AndAlso Not IsNothing(dtTeamDtl) Then
                strSomeScript &= "if(!QualityIssue_TeamDesc_Save()) return false;" & vbNewLine
            End If
            If intMode > 0 AndAlso Trim(strQIHdrID) <> "" AndAlso Not IsNothing(dtItemDtl) Then
                strSomeScript &= "if(!QualityIssue_ItemRef_Save()) return false;" & vbNewLine
            End If
            If intMode > 0 AndAlso Trim(strQIHdrID) <> "" AndAlso Not IsNothing(dtPODtl) Then
                strSomeScript &= "if(!QualityIssue_PO_Save()) return false;" & vbNewLine
            End If
            strSomeScript &= "   // ------ End - Fetch Details to Save --------------- " & vbNewLine

            strSomeScript &= "   // ------ Set Variables ----------------------------- " & vbNewLine
            strSomeScript &= "   SetValueByID('hdActionType', '', iAction);" & vbNewLine
            strSomeScript &= "   // ------ End - Set Variables ----------------------- " & vbNewLine


            strSomeScript &= "   // ------ If Close; Prompt for Reason --------------- " & vbNewLine
            strSomeScript &= "   if(iAction == 9) {" & vbNewLine
            strSomeScript &= "       jsC1Window_Show(jRootPath + '/Helps/CancellationReason.aspx?GenId=560&OptionID=" & strOptionID & "&CancelID=&CancelDs=&ReturnField=hdResolutionReason&PostActionButton=" & btnSubmit.ClientID & "', 'Specify Resolution...', 1, false, false, 360, 250);" & vbNewLine
            strSomeScript &= "       return;" & vbNewLine
            strSomeScript &= "   } // Close " & vbNewLine
            strSomeScript &= "   // -------------------------------------------------- " & vbNewLine

            strSomeScript &= "   // ------ Prompt to Confirm ------------------------- " & vbNewLine
            strSomeScript &= "   if(!IsBlank(sAction)) {" & vbNewLine
            strSomeScript &= "       if(!confirm('Are you sure to ' + sAction + ' the selected Record?')) return;" & vbNewLine
            strSomeScript &= "   } // Prompt " & vbNewLine
            strSomeScript &= "   // -------------------------------------------------- " & vbNewLine

            strSomeScript &= "   SetAttributeByID('" & btnSubmit.ClientID & "', '', 'click', '');" & vbNewLine

            strSomeScript &= "   return true;" & vbNewLine
            strSomeScript &= "}" & vbNewLine
            ' ---------------------------------------------------------------------------------------------


            Return strSomeScript
        End Function

        Private Function Header_GetData() As Boolean
            Dim blnDirty As Boolean

            If Trim(strQIHdrID) = "" Then
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CustomerID", Trim(Request("hdCustomerID")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Customer", Trim(Request("txtCustomer")), blnDirty)

                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "VendorID", Trim(Request("hdVendorID")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Vendor", Trim(Request("txtVendor")), blnDirty)
            Else
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "DepartmentID", Trim(Request("cboDepartment")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "BuyerID", Trim(Request("cboBuyer")), blnDirty)
            End If

            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "QualityIssueNo", Trim(Request("txtQualityIssueNo")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "QualityIssueDt", Trim(Request("txtQualityIssueDt")), blnDirty, "D")
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "QualityReceiptDt", Trim(Request("txtQualityReceiptDt")), blnDirty, "D")
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "QualityIssueNatureID", Trim(Request("cboQualityIssueNature")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "SendIntimation", Val(Request("chkSendIntimation")), blnDirty)

            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "IssueDescr", Trim(Request("txtIssueDescr")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Remarks", Trim(Request("txtRemark")), blnDirty)

            Return blnDirty
        End Function
        Private Function Header_SaveData() As Boolean
            Dim blnHdrDirty, blnTeamDirty, blnItemDirty, blnPODirty As Boolean

            ' -- Get Data from Forms to DataTables -----------------------------------------
            sStakeHolderIDs = "" : sNewStakeHolderIDs = ""
            blnHdrDirty = Header_GetData()
            blnTeamDirty = TeamDetails_GetData()
            blnItemDirty = ItemDetails_GetData()
            blnPODirty = PODetails_GetData()
            ' ------------------------------------------------------------------------------

            ' -- Server Side Validation ----------------------------------------------------
            If Trim(dtHdr.Rows(0).Item("CustomerID")) = "" Then
                ErrorCode2Msg("Customer is not mentioned!!!")
                Return False
            End If

            If Trim(dtHdr.Rows(0).Item("VendorID")) = "" Then
                ErrorCode2Msg("Vendor is not mentioned!!!")
                Return False
            End If

            If Trim(dtHdr.Rows(0).Item("QualityIssueNo")) <> "" Then
                strQry = " Select pRowID From QualityIssueHdr " & _
                    " Where QualityIssueNo = '" & Replace(Trim(dtHdr.Rows(0).Item("QualityIssueNo")), "'", "''") & "' " & _
                    "       And pRowID <> '" & strQIHdrID & "' "
                DataSet = CommonFxn.GetData(strQry)
                If DataSet.Tables(0).Rows.Count > 0 Then
                    ErrorCode2Msg("Quality Issue No. already exists !!!")
                    Return False
                End If
            End If
            ' ------------------------------------------------------------------------------

            ' ---- Save Header -------------------------------------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Return False
            End If

            If blnHdrDirty Or Trim(strQIHdrID) = "" Then
                If Trim(strQIHdrID) = "" Then
                    strQIHdrID = CommonFxn.GenerateNewID("QualityIssueHdr")
                    strQry = "Insert into QualityIssueHdr (pRowID, LocID, CustomerID, DepartmentID, BuyerID, VendorID, " & _
                        " QualityIssueNo, QualityIssueDt, QualityReceiptDt, QualityIssueNatureID, IssueDescr, SendIntimation, Remarks, " & _
                        " Status, recEnable, recDirty, recUser, recAddUser) " & _
                        " VALUES ('" & strQIHdrID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("CustomerID")) = "", "Null", "'" & dtHdr.Rows(0).Item("CustomerID") & "'") & ", " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("DepartmentID")) = "", "Null", "'" & dtHdr.Rows(0).Item("DepartmentID") & "'") & ", " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("BuyerID")) = "", "Null", "'" & dtHdr.Rows(0).Item("BuyerID") & "'") & ", " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("VendorID")) = "", "Null", "'" & dtHdr.Rows(0).Item("VendorID") & "'") & ", " & _
                        " " & _
                        " '" & Replace(Trim(dtHdr.Rows(0).Item("QualityIssueNo")), "'", "''") & "', " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("QualityIssueDt"), intDtFormat), intDtFormat) & ", " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("QualityReceiptDt"), intDtFormat), intDtFormat) & ", " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("QualityIssueNatureID")) = "", "Null", "'" & dtHdr.Rows(0).Item("QualityIssueNatureID") & "'") & ", " & _
                        " '" & Replace(dtHdr.Rows(0).Item("IssueDescr"), "'", "''") & "', " & _
                        " " & Val(dtHdr.Rows(0).Item("SendIntimation")) & ", " & _
                        " '" & Replace(dtHdr.Rows(0).Item("Remarks"), "'", "''") & "', " & _
                        " 0, 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "' ) "
                    If CommonFxn.ExecuteQuery(strQry, strQIHdrID, "Insertion", "QualityIssueHdr") < 0 Then
                        CommonFxn.ExecuteQuery("Rollback Tran")
                        ErrorCode2Msg("Could not Insert the  Header Information !!")
                        strQIHdrID = ""
                        Return False
                    End If
                    If Val(dtHdr.Rows(0).Item("SendIntimation")) < 1 Then
                        UpdateCommentInfo(strQIHdrID, "", 16, CommonFxn.User.ID)
                    End If
                Else
                    strQry = " Update QualityIssueHdr set " & _
                        " DepartmentID = " & IIf(Trim(dtHdr.Rows(0).Item("DepartmentID")) = "", "Null", "'" & dtHdr.Rows(0).Item("DepartmentID") & "'") & ", " & _
                        " BuyerID = " & IIf(Trim(dtHdr.Rows(0).Item("BuyerID")) = "", "Null", "'" & dtHdr.Rows(0).Item("BuyerID") & "'") & ", " & _
                        " " & _
                        " QualityIssueNo = '" & Replace(Trim(dtHdr.Rows(0).Item("QualityIssueNo")), "'", "''") & "', " & _
                        " QualityIssueDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("QualityIssueDt"), intDtFormat), intDtFormat) & ", " & _
                        " QualityReceiptDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("QualityReceiptDt"), intDtFormat), intDtFormat) & ", " & _
                        " QualityIssueNatureID = " & IIf(Trim(dtHdr.Rows(0).Item("QualityIssueNatureID")) = "", "Null", "'" & dtHdr.Rows(0).Item("QualityIssueNatureID") & "'") & ", " & _
                        " IssueDescr = '" & Replace(dtHdr.Rows(0).Item("IssueDescr"), "'", "''") & "', " & _
                        " SendIntimation = " & Val(dtHdr.Rows(0).Item("SendIntimation")) & ", " & _
                        " Remarks = '" & Replace(dtHdr.Rows(0).Item("Remarks"), "'", "''") & "', " & _
                        " recEnable = 1, recDirty = 1, recUser = '" & CommonFxn.User.ID & "', recDt=getDate() " & _
                        " Where pRowID = '" & Trim(strQIHdrID) & "' "
                    If CommonFxn.ExecuteQuery(strQry, strQIHdrID, "Updation", "QualityIssueHdr") < 0 Then
                        CommonFxn.ExecuteQuery("Rollback Tran")
                        ErrorCode2Msg("Could not Update Header Information !!")
                        Return False
                    End If
                End If
            End If
            ' ------------------------------------------------------------------------------

            ' ---- Save Team Details -------------------------------------------------------
            If blnTeamDirty Then
                If Not TeamDetails_SaveData() Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Could not Update Team Information !!")
                    Return False
                End If
            End If
            ' ------------------------------------------------------------------------------

            ' ---- Save Item Details -------------------------------------------------------
            If blnItemDirty Then
                If Not ItemDetails_SaveData() Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Could not Update Item Information !!")
                    Return False
                End If
            End If
            ' ------------------------------------------------------------------------------

            ' ---- Save PO Details ---------------------------------------------------------
            If blnPODirty Then
                If Not PODetails_SaveData() Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Could not Update PO Information !!")
                    Return False
                End If
            End If
            ' ------------------------------------------------------------------------------
            CommonFxn.ExecuteQuery("Commit Tran")

            Return True
        End Function
#End Region

#Region " Team Details "
        Private Sub TeamDetails_LoadData()
            If Trim(strQIHdrID) = "" Then Return

            ' --------- Load Team details ---------------------------------------
            strQry = " Select qiDtl.pRowID, qiDtl.SubTeamHdrID, sHdr.HeadUserID As UserID, " & _
                "   TeamName = sHdr.UserName + ' (' + sHdr.TeamTypeDescr + ')', " & _
                "   1 as IsSelected, 0 as recDirty " & _
                " From QualityIssueTeamDtl qiDtl " & _
                " INNER JOIN SubTeamHeader sHdr on sHdr.pRowID = qiDtl.SubTeamHdrID " & _
                " WHERE qiDtl.QualityIssueHdrID = '" & Trim(strQIHdrID) & "' " & _
                " ORDER BY qiDtl.pRowID "
            '' ------------------------------------------------------------------
            DataSet = CommonFxn.GetData(strQry)
            dtTeamDtl = DataSet.Tables(0)
        End Sub

        Public Sub TeamDetails_DisplayData()
            If Trim(strQIHdrID) = "" OrElse IsNothing(dtTeamDtl) Then Exit Sub

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "QITeamDetails")
            '================= Team Details ==========================================================
            Response.Write("<table id='exHdrQITeamDetails' name='exHdrQITeamDetails' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "QITeamDetails" & Chr(34) & ",true)' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " id='exImgQITeamDetails' name='exImgQITeamDetails' />")
            Response.Write("</td>")
            Response.Write("<td nowrap  colspan='4' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='TeamDetails' name='TeamDetails' class='questext2 Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "QITeamDetails" & Chr(34) & ",true)'>Team Details</a>")
            Response.Write("<input type='hidden' id='hdQualityIssue_TeamDesc_AddRowID' name='hdQualityIssue_TeamDesc_AddRowID' />")
            Response.Write("<input type='hidden' id='hdQualityIssue_TeamDesc_AddRowDs' name='hdQualityIssue_TeamDesc_AddRowDs' />")
            Response.Write("<input type='hidden' id='hdQualityIssue_TeamDesc_SaveDtl' name='hdQualityIssue_TeamDesc_SaveDtl' />")
            Response.Write("<input type='button' id='btnQualityIssue_TeamDesc_AddRow' name='btnQualityIssue_TeamDesc_AddRow' onclick='QualityIssue_TeamDesc_HelpSelected()' style='width: 0px; height: 0px;display: none' />")
            Response.Write("</td>")

            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver' id='exQITeamDetails' name='exQITeamDetails' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            If intMode > 0 Then Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='javascript:QualityIssue_TeamDesc_OpenHelp()'>Add</a>")
            Response.Write("&nbsp;</td>")

            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver questext2 Bold' id='exQITeamDetailsNot' name='exQITeamDetailsNot' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "none", "") & "'>")
            If dtTeamDtl.Rows.Count > 0 Then
                Response.Write("[" & Format(dtTeamDtl.Rows.Count, "##,##0") & "]")
            Else : Response.Write("<span class='ErrorMessage'>None</span>")
            End If
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr id='exQITeamDetails' name='exQITeamDetails' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' width='100%' nowrap align='Left' valign='top' class=''>")
            Response.Write("<table id='QualityIssue_TeamDesc_Table' name='QualityIssue_TeamDesc_Table' cellspacing='0' cellpadding='2' width='100%' border='0'></table>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
            '================= End - Team Details ====================================================
        End Sub
        Protected Function TeamDetails_BuildClientSideScript() As String
            Dim strSomeScript As String
            Dim iLoop As Integer
            strSomeScript = ""

            ' ---------- Initiate JS ----------------------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("QualityIssue_TeamDescJS", "Scripts/QualityIssue_TeamDesc.js")
            strSomeScript &= "QualityIssue_TeamDesc_setVars(" & intMode & ", " & CommonFxn.User.ScreenType & ", " & intStatus & ");" & vbNewLine
            ' ------------------------------ ---------------------------------------------------------------

            ' --- Put Data ---------------------------------------------------------------------------------
            If Trim(strQIHdrID) <> "" AndAlso Not IsNothing(dtTeamDtl) Then
                For iLoop = 0 To dtTeamDtl.Rows.Count - 1
                    ' -- Put Row Data -----------------------------------------------
                    strSomeScript &= "QualityIssue_TeamDesc_addItem( '" & Trim(dtTeamDtl.Rows(iLoop).Item("pRowID")) & "', " _
                        & " '" & Replace(Trim(dtTeamDtl.Rows(iLoop).Item("TeamName")), "'", "&#39;") & "', " _
                        & " '" & Replace(Trim(dtTeamDtl.Rows(iLoop).Item("SubTeamHdrID")), "'", "&#39;") & "', " _
                        & " " & Val(dtTeamDtl.Rows(iLoop).Item("IsSelected")) & ");" & vbNewLine
                    ' ---------------------------------------------------------------
                Next
            End If
            ' ----------------------------------------------------------------------------------------------

            ' ------- Set Index ---------------------------------------------------------------------------
            strSomeScript &= "QualityIssue_TeamDesc_SetIndex(QualityIssue_TeamDesc_Heading_Rows);" & vbNewLine
            ' ----------------------------------------------------------------------------------------------
            Return strSomeScript
        End Function

        Private Function TeamDetails_GetData() As Boolean
            If IsNothing(dtTeamDtl) Then Return False

            Dim arrRow(), arrTemp() As String
            Dim intCount As Integer
            Dim drTeamDtl(), drTeamNewDtl As DataRow
            Dim blnDirty As Boolean = False

            If Trim(Request("hdQualityIssue_TeamDesc_SaveDtl")) = "" Then Return False
            arrRow = Split(Trim(Request("hdQualityIssue_TeamDesc_SaveDtl")), "~")
            If IsNothing(arrRow) Then Return False

            For intCount = 0 To arrRow.Length - 1
                arrTemp = Split(arrRow(intCount), "|")
                If arrTemp.Length < 4 Then ReDim Preserve arrTemp(3)
                drTeamDtl = dtTeamDtl.Select("SubTeamHdrID='" & Trim(arrTemp(2)) & "'")

                If drTeamDtl.Length = 0 Then
                    If Val(arrTemp(3)) > 0 Then sNewStakeHolderIDs &= "|" & Trim(arrTemp(2)) & "|"
                    drTeamNewDtl = dtTeamDtl.NewRow()
                    drTeamNewDtl.Item("pRowID") = ""
                    drTeamNewDtl.Item("TeamName") = Trim(arrTemp(1))
                    drTeamNewDtl.Item("SubTeamHdrID") = Trim(arrTemp(2))
                    drTeamNewDtl.Item("IsSelected") = Val(arrTemp(3))
                    drTeamNewDtl.Item("UserID") = ""
                    drTeamNewDtl.Item("recDirty") = 1
                    dtTeamDtl.Rows.Add(drTeamNewDtl)
                    blnDirty = True
                Else
                    If Val(arrTemp(3)) > 0 Then sStakeHolderIDs &= "|" & Trim(arrTemp(2)) & "|"
                    If drTeamDtl(0).Item("IsSelected") <> Val(arrTemp(3)) Then
                        drTeamDtl(0).Item("IsSelected") = Val(arrTemp(3))
                        drTeamDtl(0).Item("recDirty") = 1
                        blnDirty = True
                    End If
                End If
            Next

            Return blnDirty
        End Function
        Private Function TeamDetails_SaveData() As Boolean
            If Trim(strQIHdrID) = "" OrElse IsNothing(dtTeamDtl) Then Return True

            Dim i As Integer
            Dim strNewRowID As String

            For i = 0 To dtTeamDtl.Rows.Count - 1
                If intMode > 1 AndAlso Val(dtTeamDtl.Rows(i).Item("recDirty")) < 1 Then Continue For

                '' Check If Exists
                strQry = " Select pRowID From QualityIssueTeamDtl " & _
                    " Where QualityIssueHdrID ='" & Trim(strQIHdrID) & "' " & _
                    "       And SubTeamHdrID = '" & Trim(dtTeamDtl.Rows(i).Item("SubTeamHdrID")) & "' "
                DataSet = CommonFxn.GetData(strQry)
                strNewRowID = "" : If DataSet.Tables(0).Rows.Count > 0 Then strNewRowID = Trim(DataSet.Tables(0).Rows(0).Item("pRowID"))

                ' If Edit Mode; Team Exists, but UnSelectd
                If intMode > 1 AndAlso Trim(strNewRowID) <> "" AndAlso Val(dtTeamDtl.Rows(i).Item("IsSelected")) < 1 Then
                    strQry = " Delete From QualityIssueTeamDtl Where pRowID = '" & Trim(strNewRowID) & "' "
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                    Continue For
                End If

                If Trim(dtTeamDtl.Rows(i).Item("SubTeamHdrID")) = "" OrElse Val(dtTeamDtl.Rows(i).Item("IsSelected")) < 1 Then Continue For

                '' Insert Now
                strNewRowID = CommonFxn.GenerateNewID("QualityIssueTeamDtl")
                strQry = " Insert into QualityIssueTeamDtl(pRowID, LocID, QualityIssueHdrID, SubTeamHdrID, recEnable, recDirty, recUser) " & _
                    " Values( '" & strNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & Trim(strQIHdrID) & "', '" & Trim(dtTeamDtl.Rows(i).Item("SubTeamHdrID")) & "', " & _
                    " 1, 1, '" & CommonFxn.User.ID & "' ) "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
            Next

            Return True
        End Function
#End Region

#Region " Item Details "
        Private Sub ItemDetails_LoadData()
            If Trim(strQIHdrID) = "" Then Return

            ' --------- Load Item details ---------------------------------------
            strQry = " Select qiDtl.pRowID, qiDtl.IsRepeat, qiDtl.POItemHdrID, " & _
                "   POItemRef.ItemRef, 1 as IsSelected, 0 as recDirty " & _
                " From QualityIssueItemDtl qiDtl " & _
                " INNER JOIN POItemRef on POItemRef.POItemHdrID = qiDtl.POItemHdrID " & _
                " Where qiDtl.QualityIssueHdrID = '" & Trim(strQIHdrID) & "' " & _
                " ORDER BY qiDtl.pRowID "
            '' ------------------------------------------------------------------
            DataSet = CommonFxn.GetData(strQry)
            dtItemDtl = DataSet.Tables(0)
        End Sub

        Public Sub ItemDetails_DisplayData()
            If Trim(strQIHdrID) = "" OrElse IsNothing(dtItemDtl) Then Return

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "QIItemDetails")
            '================= Item Ref Details ==========================================================
            Response.Write("<table id='exHdrQIItemDetails' name='exHdrQIItemDetails' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "QIItemDetails" & Chr(34) & ",true)' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgQIItemDetails' id='exImgQIItemDetails' />")
            Response.Write("</td>")
            Response.Write("<td nowrap  colspan='4' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='ItemDetails' name='ItemDetails' class='questext Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "QIItemDetails" & Chr(34) & ",true)'>")
            Response.Write("Item References")
            Response.Write("</a>")
            Response.Write("<input type='hidden' id='hdQualityIssue_ItemRef_AddRowID' name='hdQualityIssue_ItemRef_AddRowID' />")
            Response.Write("<input type='hidden' id='hdQualityIssue_ItemRef_AddRowDs' name='hdQualityIssue_ItemRef_AddRowDs' />")
            Response.Write("<input type='hidden' id='hdQualityIssue_ItemRef_SaveDtl' name='hdQualityIssue_ItemRef_SaveDtl' />")
            Response.Write("<input type='button' id='btnQualityIssue_ItemRef_AddRow' name='btnQualityIssue_ItemRef_AddRow' onclick='QualityIssue_ItemRef_HelpSelected()' style='width: 0px; height: 0px; display:none' />")
            Response.Write("</td>")

            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver' id='exQIItemDetails' name='exQIItemDetails' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            If intMode > 0 Then Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='javascript:QualityIssue_ItemRef_OpenHelp()'>Add</a>")
            Response.Write("&nbsp;</td>")

            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver questext2 Bold' id='exQIItemDetailsNot' name='exQIItemDetailsNot' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "none", "") & "'>")
            If dtItemDtl.Rows.Count > 0 Then
                Response.Write("[" & Format(dtItemDtl.Rows.Count, "##,##0") & "]")
            Else : Response.Write("<span class='ErrorMessage'>None</span>")
            End If
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")


            Response.Write("<tr id='exQIItemDetails' name='exQIItemDetails' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' width='100%' nowrap align='Left' valign='top' class=''>")
            Response.Write("<table id='QualityIssue_ItemRef_Table' name='QualityIssue_ItemRef_Table' cellspacing='0' cellpadding='2' width='100%' border='0'></table>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
            '================= End - Item Ref Details ====================================================
        End Sub
        Protected Function ItemDetails_BuildClientSideScript() As String
            Dim strSomeScript As String
            Dim iLoop As Integer
            strSomeScript = ""

            ' ---------- Initiate JS ----------------------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("QualityIssue_ItemRefJS", "Scripts/QualityIssue_ItemRef.js")
            strSomeScript &= "QualityIssue_ItemRef_setVars(" & intMode & ", " & CommonFxn.User.ScreenType & ", " & intStatus & ", " _
                & " '" & Trim(strQIHdrID) & "', '" & Trim(dtHdr.Rows(0).Item("CustomerID")) & "',  " _
                & " '" & Trim(dtHdr.Rows(0).Item("VendorID")) & "');" & vbNewLine
            ' ---------------------------------------------------------------------------------------------

            ' --- Put Data ---------------------------------------------------------------------------------
            If Trim(strQIHdrID) <> "" AndAlso Not IsNothing(dtItemDtl) Then
                For iLoop = 0 To dtItemDtl.Rows.Count - 1
                    ' -- Put Row Data -----------------------------------------------
                    strSomeScript &= "QualityIssue_ItemRef_addItem( '" & Trim(dtItemDtl.Rows(iLoop).Item("pRowID")) & "', " _
                        & " '" & FrontObject.FixJSText(Replace(Trim(dtItemDtl.Rows(iLoop).Item("ItemRef")), "\", "\\")) & "', " _
                        & " '" & Trim(dtItemDtl.Rows(iLoop).Item("POItemHdrID")) & "', " _
                        & " " & Val(dtItemDtl.Rows(iLoop).Item("IsRepeat")) & "," _
                        & " " & Val(dtItemDtl.Rows(iLoop).Item("IsSelected")) & " );" & vbNewLine
                    ' ---------------------------------------------------------------
                Next
            End If
            ' ----------------------------------------------------------------------------------------------

            ' ------- Set Index ---------------------------------------------------------------------------
            strSomeScript &= "QualityIssue_ItemRef_SetIndex(QualityIssue_ItemRef_Heading_Rows);" & vbNewLine
            ' ----------------------------------------------------------------------------------------------
            Return strSomeScript
        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function ItemDetails_IsItemRepeat(ByVal strCustomerID As String, ByVal strDeptID As String, ByVal strVendorID As String, ByVal strPOItemHdrID As String, ByVal strQualityIssueHeaderID As String) As String

            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            strQry = "Select qiDtl.pRowID FROM QualityIssueItemDtl qiDtl " & _
              " Inner Join QualityIssueHdr quHdr on qiHdr.pRowID = qiDtl.QualityIssueHdrID " & _
              " Where qiHdr.CustomerID = '" & Trim(strCustomerID) & "' And qiHdr.VendorID = '" & Trim(strVendorID) & "'  " & _
              " " & IIf(Trim(strDeptID) <> "", " And qiHdr.DepartmentID = '" & Trim(strDeptID) & "'", "") & _
              "     And qiDtl.POItemHdrID = '" & Trim(strPOItemHdrID) & "'  " & _
              "     And qiHdr.pRowID <> '" & Trim(strQualityIssueHeaderID) & "'  "
            DataSet = CommonFxn.GetData(strQry)

            Return IIf(DataSet.Tables(0).Rows.Count > 0, "1", "0")
        End Function

        Private Function ItemDetails_GetData() As Boolean
            If IsNothing(dtItemDtl) Then Return False

            Dim arrRow(), arrTemp() As String
            Dim intCount As Integer
            Dim drItemDtl(), drItemNewDtl As DataRow
            Dim blnDirty As Boolean = False

            If Trim(Request("hdQualityIssue_ItemRef_SaveDtl")) = "" Then Return False
            arrRow = Split(Trim(Request("hdQualityIssue_ItemRef_SaveDtl")), "~")
            If IsNothing(arrRow) Then Return False

            For intCount = 0 To arrRow.Length - 1
                arrTemp = Split(arrRow(intCount), "|")
                If arrTemp.Length < 5 Then ReDim Preserve arrTemp(4)
                drItemDtl = dtItemDtl.Select("POItemHdrID='" & Trim(arrTemp(2)) & "'")

                If drItemDtl.Length = 0 Then
                    drItemNewDtl = dtItemDtl.NewRow()
                    drItemNewDtl.Item("pRowID") = ""
                    drItemNewDtl.Item("ItemRef") = Trim(arrTemp(1))
                    drItemNewDtl.Item("POItemHdrID") = Trim(arrTemp(2))
                    drItemNewDtl.Item("IsRepeat") = Val(arrTemp(3))
                    drItemNewDtl.Item("IsSelected") = Val(arrTemp(4))
                    drItemNewDtl.Item("recDirty") = 1
                    dtItemDtl.Rows.Add(drItemNewDtl)
                    blnDirty = True
                Else
                    If Val(drItemDtl(0).Item("IsRepeat")) <> Val(arrTemp(3)) _
                            Or Val(drItemDtl(0).Item("IsSelected")) <> Val(arrTemp(4)) Then
                        drItemDtl(0).Item("IsRepeat") = Val(arrTemp(3))
                        drItemDtl(0).Item("IsSelected") = Val(arrTemp(4))
                        drItemDtl(0).Item("recDirty") = 1
                        blnDirty = True
                    End If
                End If
            Next
            Return blnDirty
        End Function
        Private Function ItemDetails_SaveData() As Boolean
            If Trim(strQIHdrID) = "" OrElse IsNothing(dtItemDtl) Then Return True

            Dim i As Integer
            Dim strNewRowID As String

            For i = 0 To dtItemDtl.Rows.Count - 1
                If intMode > 1 AndAlso Val(dtItemDtl.Rows(i).Item("recDirty")) < 1 Then Continue For

                '' Check If Exists
                strQry = " Select pRowID From QualityIssueItemDtl " & _
                    " Where QualityIssueHdrID ='" & Trim(strQIHdrID) & "' " & _
                    "       And POItemHdrID = '" & Trim(dtItemDtl.Rows(i).Item("POItemHdrID")) & "' "
                DataSet = CommonFxn.GetData(strQry)
                strNewRowID = "" : If DataSet.Tables(0).Rows.Count > 0 Then strNewRowID = Trim(DataSet.Tables(0).Rows(0).Item("pRowID"))

                ' If Edit Mode; Item Exists
                If intMode > 1 AndAlso Trim(strNewRowID) <> "" Then
                    If Val(dtItemDtl.Rows(i).Item("IsSelected")) < 1 Then       '' Delete If UnSelectd
                        strQry = " Delete From QualityIssueItemDtl Where pRowID = '" & Trim(strNewRowID) & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                    ElseIf intMode = 1 OrElse Val(dtItemDtl.Rows(i).Item("recDirty")) > 0 Then       '' Update If Modified
                        strQry = " Update QualityIssueItemDtl Set IsRepeat = " & Val(dtItemDtl.Rows(i).Item("IsRepeat")) & ", " & _
                            " recEnable=1, recDirty=1, recUser = '" & CommonFxn.User.ID & "', recDt = getdate() " & _
                            " Where pRowID = '" & Trim(strNewRowID) & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                    End If
                    Continue For
                End If

                If Trim(dtItemDtl.Rows(i).Item("POItemHdrID")) = "" OrElse Val(dtItemDtl.Rows(i).Item("IsSelected")) < 1 Then Continue For

                '' Insert Now
                strNewRowID = CommonFxn.GenerateNewID("QualityIssueItemDtl")
                strQry = " Insert into QualityIssueItemDtl(pRowID, LocID, QualityIssueHdrID, POItemHdrID, IsRepeat, recEnable, recDirty, recUser, recAddUser) " & _
                    " Values( '" & strNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & Trim(strQIHdrID) & "', " & _
                    " " & IIf(Trim(dtItemDtl.Rows(i).Item("POItemHdrID")) = "", "Null", "'" & dtItemDtl.Rows(i).Item("POItemHdrID") & "'") & ", " & _
                    " " & Val(dtItemDtl.Rows(i).Item("IsRepeat")) & ", " & _
                    " 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "' ) "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
            Next

            Return True
        End Function
#End Region

#Region " PO Details "
        Private Sub PODetails_LoadData()
            If Trim(strQIHdrID) = "" Then Return

            ' --------- Load PO details -----------------------------------------
            strQry = " Select qiDtl.pRowID, qiDtl.POID, " & _
                "   PONo = (CASE lTrim(rTrim(ISNULL(POHdr.BuyerPONo, ''))) WHEN '' THEN ISNULL(POHdr.IIPONo, '') ELSE ISNULL(POHdr.BuyerPONo, '') END) " & _
                "               + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END), " & _
                "   ISNULL(POHdr.BuyerPODt, POHdr.ReciptDate) As PODt, " & _
                "   0 as recDirty, 1 as IsSelected " & _
                " From QualityIssuePODtl qiDtl " & _
                " Left Join POHdr On POHdr.pRowID = qiDtl.POID " & _
                " Where qiDtl.QualityIssueHdrID = '" & Trim(strQIHdrID) & "' " & _
                " ORDER BY qiDtl.pRowID "
            '' ------------------------------------------------------------------
            DataSet = CommonFxn.GetData(strQry)
            dtPODtl = DataSet.Tables(0)
        End Sub
        Public Sub PODetails_DisplayData()
            If Trim(strQIHdrID) = "" OrElse IsNothing(dtPODtl) Then Return

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "QIPODetails")
            '================= PO Details ==========================================================
            Response.Write("<table id='exHdrQIPODetails' name='exHdrQIPODetails' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "QIPODetails" & Chr(34) & ",true)' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " id='exImgQIPODetails' name='exImgQIPODetails' />")
            Response.Write("</td>")
            Response.Write("<td nowrap  colspan='4' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='PODetails' name='PODetails' class='questext2 Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "QIPODetails" & Chr(34) & ",true)'>")
            Response.Write("PO Details")
            Response.Write("</a>")
            Response.Write("<input type='hidden' id='hdQualityIssue_PO_AddRowID' name='hdQualityIssue_PO_AddRowID' />")
            Response.Write("<input type='hidden' id='hdQualityIssue_PO_AddRowDs' name='hdQualityIssue_PO_AddRowDs' />")
            Response.Write("<input type='hidden' id='hdQualityIssue_PO_SaveDtl' name='hdQualityIssue_PO_SaveDtl' />")
            Response.Write("<input type='button' id='btnQualityIssue_PO_AddRow' name='btnQualityIssue_PO_AddRow' onclick='QualityIssue_PO_HelpSelected()' style='width: 0px; height: 0px; display:none' />")
            Response.Write("</td>")

            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver' id='exQIPODetails' name='exQIPODetails' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            If intMode > 0 Then
                Response.Write("&nbsp;Add&nbsp;")
                Response.Write("<img style='cursor: pointer' onclick='QualityIssue_PO_OpenHelp(1)' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/filter.gif' name='imgHelpPOFilter' id='imgHelpPOFilter' TabIndex='25' />")
                Response.Write("<img style='cursor: pointer' onclick='QualityIssue_PO_OpenHelp(0)' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' name='imgHelpPOAny' id='imgHelpPOAny' TabIndex='25' />")
                '' Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='javascript:QualityIssue_PO_OpenHelp(0)'>Add</a>")
            End If
            Response.Write("&nbsp;</td>")

            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver questext2 Bold' id='exQIPODetailsNot' name='exQIPODetailsNot' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "none", "") & "'>")
            If dtPODtl.Rows.Count > 0 Then
                Response.Write("[" & Format(dtPODtl.Rows.Count, "##,##0") & "]")
            Else : Response.Write("<span class='ErrorMessage'>None</span>")
            End If
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr id='exQIPODetails' name='exQIPODetails' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' width='100%' nowrap align='Left' valign='middle' class=''>")
            Response.Write("<table id='QualityIssue_PO_Table' name='QualityIssue_PO_Table' cellspacing='0' cellpadding='2' width='100%' border='0'></table>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
            '================= End - PO Details ====================================================
        End Sub
        Protected Function PODetails_BuildClientSideScript() As String
            Dim strSomeScript As String
            Dim iLoop As Integer
            strSomeScript = ""

            ' ---------- Initiate JS ----------------------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("QualityIssue_POJS", "Scripts/QualityIssue_PO.js")
            strSomeScript &= "QualityIssue_PO_setVars(" & intMode & ", " & CommonFxn.User.ScreenType & ", " & intStatus & ", " _
                & " '" & Trim(strQIHdrID) & "', '" & Trim(dtHdr.Rows(0).Item("CustomerID")) & "',  " _
                & " '" & Trim(dtHdr.Rows(0).Item("VendorID")) & "');" & vbNewLine
            ' ---------------------------------------------------------------------------------------------

            ' --- Put Data ---------------------------------------------------------------------------------
            If Trim(strQIHdrID) <> "" AndAlso Not IsNothing(dtPODtl) Then
                For iLoop = 0 To dtPODtl.Rows.Count - 1
                    ' -- Put Row Data -----------------------------------------------
                    strSomeScript &= "QualityIssue_PO_addItem( '" & Trim(dtPODtl.Rows(iLoop).Item("pRowID")) & "', " _
                        & " '" & Trim(dtPODtl.Rows(iLoop).Item("POID")) & "', " _
                        & " '" & FrontObject.FixJSText(Trim(dtPODtl.Rows(iLoop).Item("PONo"))) & "', " _
                        & " '" & CommonFxn.DateCheck.DateToString(dtPODtl.Rows(iLoop).Item("PODt")) & "', " _
                        & " " & Val(dtPODtl.Rows(iLoop).Item("IsSelected")) & ");" & vbNewLine
                    ' ---------------------------------------------------------------
                Next
            End If
            ' ----------------------------------------------------------------------------------------------

            ' ------- Set Index ---------------------------------------------------------------------------
            strSomeScript &= "QualityIssue_PO_SetIndex(QualityIssue_PO_Heading_Rows);" & vbNewLine
            ' ----------------------------------------------------------------------------------------------
            Return strSomeScript
        End Function
        Private Function PODetails_GetData() As Boolean
            If IsNothing(dtPODtl) Then Return False

            Dim arrRow(), arrTemp() As String
            Dim intCount As Integer
            Dim drPoDtl(), drPoNewDtl As DataRow
            Dim blnDirty As Boolean = False

            If Trim(Request("hdQualityIssue_PO_SaveDtl")) = "" Then Return False
            arrRow = Split(Trim(Request("hdQualityIssue_PO_SaveDtl")), "~")
            If IsNothing(arrRow) Then Return False

            For intCount = 0 To arrRow.Length - 1
                arrTemp = Split(arrRow(intCount), "|")
                If arrTemp.Length < 5 Then ReDim Preserve arrTemp(4)
                drPoDtl = dtPODtl.Select("POID='" & Trim(arrTemp(1)) & "'")

                If drPoDtl.Length = 0 Then
                    drPoNewDtl = dtPODtl.NewRow()
                    drPoNewDtl.Item("pRowID") = ""
                    drPoNewDtl.Item("POID") = Trim(arrTemp(1))
                    drPoNewDtl.Item("PONo") = Trim(arrTemp(2))
                    drPoNewDtl.Item("PODt") = CommonFxn.DateCheck.GetStringToDate(Trim(arrTemp(3)), 0)
                    drPoNewDtl.Item("IsSelected") = Val(arrTemp(4))
                    drPoNewDtl.Item("recDirty") = 1
                    dtPODtl.Rows.Add(drPoNewDtl)
                    blnDirty = True
                Else
                    If drPoDtl(0).Item("IsSelected") <> Val(arrTemp(4)) Then
                        drPoDtl(0).Item("IsSelected") = Val(arrTemp(4))
                        drPoDtl(0).Item("recDirty") = 1
                        blnDirty = True
                    End If
                End If
            Next
            Return blnDirty
        End Function
        Private Function PODetails_SaveData() As Boolean
            If Trim(strQIHdrID) = "" OrElse IsNothing(dtPODtl) Then Return True

            Dim i As Integer
            Dim strNewRowID As String

            For i = 0 To dtPODtl.Rows.Count - 1
                If intMode > 1 AndAlso Val(dtPODtl.Rows(i).Item("recDirty")) < 1 Then Continue For

                '' Check If Exists
                strQry = " Select pRowID From QualityIssuePODtl " & _
                    " Where QualityIssueHdrID ='" & Trim(strQIHdrID) & "' " & _
                    "       And POID = '" & Trim(dtPODtl.Rows(i).Item("POID")) & "' "
                DataSet = CommonFxn.GetData(strQry)
                strNewRowID = "" : If DataSet.Tables(0).Rows.Count > 0 Then strNewRowID = Trim(DataSet.Tables(0).Rows(0).Item("pRowID"))

                ' If Edit Mode; PO Exists, but UnSelectd
                If intMode > 1 AndAlso Trim(strNewRowID) <> "" AndAlso Val(dtPODtl.Rows(i).Item("IsSelected")) < 1 Then
                    strQry = " Delete From QualityIssuePODtl Where pRowID = '" & Trim(strNewRowID) & "' "
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                    Continue For
                End If

                If Trim(dtPODtl.Rows(i).Item("POID")) = "" OrElse Val(dtPODtl.Rows(i).Item("IsSelected")) < 1 Then Continue For

                '' Insert Now
                strNewRowID = CommonFxn.GenerateNewID("QualityIssuePODtl")
                strQry = " Insert into QualityIssuePODtl(pRowID, LocID, QualityIssueHdrID, POID, recEnable, recDirty, recUser) " & _
                    " Values( '" & strNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & Trim(strQIHdrID) & "', '" & Trim(dtPODtl.Rows(i).Item("POID")) & "', " & _
                    " 1, 1, '" & CommonFxn.User.ID & "' ) "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
            Next

            Return True
        End Function
#End Region

#Region " Comment Details "
        Private Sub CommentDetails_LoadData()
            If Trim(strQIHdrID) = "" Then Return

            ' --------- Load Comment Details ------------------------------------
            strQry = " Select Comment.pRowID, Comment.Description, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",Comment.recAddDt) recDt, " & _
                " DateDiff(d, DateAdd(ss," & CommonFxn.User.TimeDiff & ",Comment.recAddDt), getdate() ) recDayDiff, " & _
                " Comment.recUser, ISNULL(UM.UserName,'') As recUserName, "
            If Not Val(dtHdr.Rows(0).Item("SendIntimation")) > 0 Then
                strQry &= " ViewCount = (Select Count(pRowID) From QualityIssueCommentLogDtl CommentLog  " & _
                    "                       Where CommentLog.QualityCommentHdrID = Comment.pRowID  " & _
                    "                           And CommentLog.recUser = '" & CommonFxn.User.ID & "'), "
            Else : strQry &= " 1 As ViewCount, "
            End If
            strQry &= " Comment.Visibility, Comment.recAddUser, 1 as IsSelected, 0 as recDirty " & _
                " From QualityIssueCommentDtl Comment " & _
                " Left join UserMaster UM on Comment.recUser = UM.pUserID " & _
                " Where Comment.QualityIssueHdrID = '" & Trim(strQIHdrID) & "' " & _
                " Order by Comment.recAddDt Desc "

            '' ------------------------------------------------------------------
            DataSet = CommonFxn.GetData(strQry)
            dtCommentDtl = DataSet.Tables(0)
        End Sub

        Public Sub CommentDetails_DisplayData()
            If Trim(strQIHdrID) = "" OrElse IsNothing(dtCommentDtl) Then Return

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "QICommentDetails")
            '================= Comment Details ==========================================================
            Response.Write("<table id='exHdrQICommentDetails' name='exHdrQICommentDetails' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "QICommentDetails" & Chr(34) & ",true)' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " id='exImgQICommentDetails' name='exImgQICommentDetails' />")
            Response.Write("</td>")
            Response.Write("<td nowrap  colspan='4' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='CommentDetails' name='CommentDetails' class='questext2 Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "QICommentDetails" & Chr(34) & ",true)'>")
            Response.Write("Comments")
            Response.Write("</a>")
            Response.Write("<input type='hidden' id='hdQualityIssue_Comment_AddRowID' name='hdQualityIssue_Comment_AddRowID' />")
            Response.Write("<input type='hidden' id='hdQualityIssue_Comment_AddRowDs' name='hdQualityIssue_Comment_AddRowDs' />")
            Response.Write("<input type='hidden' id='hdQualityIssue_Comment_SaveDtl' name='hdQualityIssue_Comment_SaveDtl' />")
            Response.Write("</td>")

            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver' id='exQICommentDetails' name='exQICommentDetails' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='javascript:QualityIssue_Comment_WriteANew()'>Add</a>")
            Response.Write("&nbsp;</td>")

            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver questext2 Bold' id='exQICommentDetailsNot' name='exQICommentDetailsNot' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "none", "") & "'>")
            If dtCommentDtl.Rows.Count > 0 Then
                Response.Write("[" & Format(dtCommentDtl.Rows.Count, "##,##0") & "]")
            Else : Response.Write("<span class='ErrorMessage'>None</span>")
            End If
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr id='exQICommentDetails' name='exQICommentDetails' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' width='100%' nowrap align='Left' valign='middle' class=''>")
            Response.Write("<table id='QualityIssue_Comment_Table' name='QualityIssue_Comment_Table' cellspacing='0' cellpadding='2' width='100%' border='0'></table>")
            Response.Write("</td>")
            Response.Write("</tr>")

            Response.Write("<tr id='exQICommentDetails' name='exQICommentDetails' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td nowrap colspan='6' width='100%' nowrap align='Left' valign='Top' class='BorderTopSiver'>")
            Response.Write("&nbsp;<a class='AncHomePage' href='javaScript:QualityIssue_Comment_WriteANew();' valign ='Top'>Write A Comment</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</table>")
            '================= End - Comment Details ====================================================
        End Sub

        Protected Function CommentDetails_BuildClientSideScript() As String
            Dim strSomeScript, sCommentOn As String
            Dim iLoop As Integer
            strSomeScript = ""

            ' ---------- Initiate JS ----------------------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("QualityIssue_CommentJS", "Scripts/QualityIssue_Comment.js")
            strSomeScript &= "QualityIssue_Comment_setVars(" & intMode & ", " & CommonFxn.User.ScreenType & ", " _
                & " " & intStatus & ", " & Val(dtHdr.Rows(0).Item("SendIntimation")) & ", " _
                & " '" & strQIHdrID & "', '" & CommonFxn.User.ID & "', '" & FrontObject.FixJSText(CommonFxn.User.Name) & "');" & vbNewLine
            ' ------------------------------ ---------------------------------------------------------------

            ' --- Put Data ---------------------------------------------------------------------------------
            If Trim(strQIHdrID) <> "" AndAlso Not IsNothing(dtCommentDtl) Then
                For iLoop = 0 To dtCommentDtl.Rows.Count - 1

                    ' Comment on
                    If Val(dtCommentDtl.Rows(iLoop).Item("recDayDiff")) > 90 Then
                        sCommentOn = Format(dtCommentDtl.Rows(iLoop).Item("recDt"), "MMM yy")
                    ElseIf Val(dtCommentDtl.Rows(iLoop).Item("recDayDiff")) > 0 Then
                        sCommentOn = Format(dtCommentDtl.Rows(iLoop).Item("recDt"), "d-MMM")
                    Else : sCommentOn = Format(dtCommentDtl.Rows(iLoop).Item("recDt"), "h:mm tt")
                    End If
                    ' -- Put Row Data -----------------------------------------------
                    strSomeScript &= "QualityIssue_Comment_addItem( '" & Trim(dtCommentDtl.Rows(iLoop).Item("pRowID")) & "', " _
                        & " '" & FrontObject.FixJSText(Trim(dtCommentDtl.Rows(iLoop).Item("recUserName"))) & "', " _
                        & " '" & sCommentOn & "', " _
                        & " '" & FrontObject.FixJSText(Trim(dtCommentDtl.Rows(iLoop).Item("Description"))) & "', " _
                        & " " & Val(dtCommentDtl.Rows(iLoop).Item("Visibility")) & ", " _
                        & " " & Val(dtCommentDtl.Rows(iLoop).Item("ViewCount")) & ", " _
                        & " " & IIf(Trim(dtCommentDtl.Rows(iLoop).Item("recAddUser")) = CommonFxn.User.ID, "1", "0") & ");" & vbNewLine
                    ' ---------------------------------------------------------------
                Next
            End If
            ' ----------------------------------------------------------------------------------------------

            ' ------- Set Index ---------------------------------------------------------------------------
            strSomeScript &= "QualityIssue_Comment_SetIndex(QualityIssue_Comment_Heading_Rows);" & vbNewLine
            ' ----------------------------------------------------------------------------------------------

            ' ------- Set Index ---------------------------------------------------------------------------
            strSomeScript &= "setTimeout('QualityIssue_Comment_setAllRead()', 5000);" & vbNewLine
            ' ----------------------------------------------------------------------------------------------
            Return strSomeScript
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function UpdateCommentInfo(ByVal sQualityIssueHdrID As String, ByVal sCommentRowID As String, ByVal iAction As Integer, ByVal sUpdateValue As String) As String
            '' iAction
            ''      1 - Update Comments
            ''      2 - Set Flag
            ''      7 - Delete Comments
            ''      10 - Mark it Unread
            ''      11 - Mark it Read
            ''      16 - Mark All Comments As Read
            Dim sValue As String
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            strQIHdrID = Trim(sQualityIssueHdrID)

            If iAction = 1 Or iAction = 2 Then
                ' ------- Update Comment Details --------------------------------------------------------------
                strQry = " Update QualityIssueCommentDtl Set " & _
                    " " & IIf(iAction = 2, "Visibility", "Description") & " = '" & Trim(sUpdateValue) & "', " & _
                    " recUser = '" & CommonFxn.User.ID & "', recDt = getdate() " & _
                    " WHERE QualityIssueHdrID = '" & Trim(sQualityIssueHdrID) & "' " & _
                    "   AND pRowID = '" & Trim(sCommentRowID) & "' "
                If CommonFxn.ExecuteQuery(strQry) >= 0 Then Return "Done"
                ' ----------------------------------------------------------------------------------------------
            ElseIf iAction = 6 Then
                ' ------- Insert Comment -----------------------------------------------------------------------
                If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then Return ""

                sValue = CommonFxn.GenerateNewID("QualityIssueCommentDtl")
                If Trim(sValue) = "" Then CommonFxn.ExecuteQuery("ROLLBACK TRAN") : Return ""

                strQry = "Insert into QualityIssueCommentDtl ( pRowID, LocID, QualityIssueHdrID, Description, Visibility, recUser, recAddUser) " & _
                     " Values ( '" & Trim(sValue) & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                     " '" & Trim(sQualityIssueHdrID) & "','" & Trim(Replace(sUpdateValue, "'", "''")) & "', " & _
                     " 2, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "')"
                If CommonFxn.ExecuteQuery(strQry) < 0 Then CommonFxn.ExecuteQuery("ROLLBACK TRAN") : Return ""

                strQry = "INSERT INTO QualityIssueCommentLogDtl (QualityIssueHdrID, QualityCommentHdrID, recUser) " & _
                     " Values ( '" & Trim(sQualityIssueHdrID) & "', '" & Trim(sValue) & "', '" & CommonFxn.User.ID & "')"
                If CommonFxn.ExecuteQuery(strQry) < 0 Then CommonFxn.ExecuteQuery("ROLLBACK TRAN") : Return ""

                CommonFxn.ExecuteQuery("Commit Tran")

                SendIntimationViaEmail(11, Trim(sCommentRowID), sUpdateValue)

                Return Trim(sValue)
                ' ----------------------------------------------------------------------------------------------
            ElseIf iAction = 10 Then
                ' ------- Mark Comment Unread -----------------------------------------------------------------
                strQry = " DELETE From QualityIssueCommentLogDtl " & _
                    " Where QualityCommentHdrID = '" & Trim(sCommentRowID) & "' " & _
                    "   AND recUser = '" & CommonFxn.User.ID & "' "
                If CommonFxn.ExecuteQuery(strQry) >= 0 Then Return "Done"
                ' ----------------------------------------------------------------------------------------------

            ElseIf iAction = 11 Or iAction = 16 Then
                ' ------- Mark Comments Read -------------------------------------------------------------------
                strQry = "INSERT INTO QualityIssueCommentLogDtl (QualityIssueHdrID, QualityCommentHdrID, recUser, recType) " & _
                    " SELECT c.QualityIssueHdrID, c.QualityCommentHdrID, '" & CommonFxn.User.ID & "' As recUser, c.recType " & _
                    " FROM ( " & _
                    "           SELECT QualityIssueHdrID, pRowID As QualityCommentHdrID, 0 As recType " & _
                    " 	            From QualityIssueCommentDtl " & _
                    " 	            Where QualityIssueHdrID = '" & Trim(sQualityIssueHdrID) & "' " & _
                    " 	        UNION " & _
                    " 	        SELECT pRowID As QualityIssueHdrID, CONVERT(char(10),null) As QualityCommentHdrID, 0 As recType " & _
                    " 	            FROM QualityIssueHdr WHERE pRowID = '" & Trim(sQualityIssueHdrID) & "' " & _
                    " 	        UNION " & _
                    " 	        SELECT pRowID As QualityIssueHdrID, CONVERT(char(10),null) As QualityCommentHdrID, 1 As recType " & _
                    " 	            FROM QualityIssueHdr WHERE pRowID = '" & Trim(sQualityIssueHdrID) & "' AND Status = 65 " & _
                    "       ) c " & _
                    " WHERE NOT EXISTS(SELECT recUser FROM QualityIssueCommentLogDtl l " & _
                    " 							WHERE ISNULL(l.QualityIssueHdrID,'') = ISNULL(c.QualityIssueHdrID,'') " & _
                    " 								AND ISNULL(l.QualityCommentHdrID,'') = ISNULL(c.QualityCommentHdrID,'') " & _
                    " 								AND ISNULL(l.recType,0) = ISNULL(c.recType,0) " & _
                    " 								AND l.recUser = '" & CommonFxn.User.ID & "' " & _
                    " 						) "
                If Trim(sCommentRowID) <> "" Then strQry &= " AND c.QualityCommentHdrID = '" & Trim(sCommentRowID) & "' "

                If CommonFxn.ExecuteQuery(strQry) >= 0 Then Return "Done"
                ' ----------------------------------------------------------------------------------------------
            ElseIf iAction = 7 Then
                ' ------- Delete Comment ----------------------------------------------------------------------
                If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then Return ""

                strQry = " DELETE From QualityIssueCommentLogDtl Where QualityCommentHdrID = '" & Trim(sCommentRowID) & "'"
                If CommonFxn.ExecuteQuery(strQry) < 0 Then CommonFxn.ExecuteQuery("ROLLBACK TRAN") : Return ""

                strQry = " DELETE From QualityIssueCommentDtl " & _
                    " WHERE QualityIssueHdrID = '" & Trim(sQualityIssueHdrID) & "' " & _
                    "   AND pRowID = '" & Trim(sCommentRowID) & "' "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then CommonFxn.ExecuteQuery("ROLLBACK TRAN") : Return ""

                CommonFxn.ExecuteQuery("Commit Tran")
                Return "Done"
                ' ----------------------------------------------------------------------------------------------
            End If

            Return ""
        End Function
#End Region

#Region " Send Intimation Via Email "
        Private Function SendIntimationViaEmail(ByVal iIntimationType As Integer, ByVal sSubTeamIDs As String, ByVal sCommentString As String) As String
            ''  iIntimationType - 0 - First Time Responsibility Added, i.e., New Issue Added; 1 - Responsibility Added; 9: Close; 11: New Comment Added; 
            Dim iLoop As Integer
            Dim sValue, sValue2, sSubject, sBody, sAttachment As String
            Dim dtEmail As DataTable

            If Trim(sSubTeamIDs) = "" Then Return True

            ' ================= Load Data =================================================================
            ' -- Load Email IDs ------------------------------------------------------------
            strQry = " SELECT DISTINCT Email FROM SubTeamHeader " _
                & "     WHERE ISNULL(Email,'') <> '' AND PATIndex('%|'+pRowID+'|%', '" & Trim(sSubTeamIDs) & "') > 0 "

            DataSet = CommonFxn.GetData(strQry)
            dtEmail = DataSet.Tables(0)
            If dtEmail.Rows.Count < 1 Then Return True
            ' ------------------------------------------------------------------------------

            ' -- Quality Issue Details -----------------------------------------------------
            If IsNothing(dtHdr) OrElse dtHdr.Rows.Count < 0 Then LoadDataTables(False)
            If IsNothing(dtHdr) OrElse dtHdr.Rows.Count < 0 Then Return False
            ' ------------------------------------------------------------------------------
            ' =============================================================================================

            ' ================= Build Mail Contents =======================================================
            sSubject = "" : sBody = "" : sAttachment = ""
            ' -- Build Subject -------------------------------------------------------------
            sValue = ""
            sValue2 = Trim(dtHdr.Rows(0).Item("QualityIssueNo"))
            If Trim(sValue2) = "" Then sValue2 = FrontObject.removeZeros(dtHdr.Rows(0).Item("pRowID"), 3)
            If Trim(sValue2) <> "" Then sValue &= IIf(Trim(sValue) = "", "", ", ") & "No. " & sValue2
            sValue2 = Trim(dtHdr.Rows(0).Item("CustomerAbbrv"))
            If Trim(sValue2) <> "" Then sValue &= IIf(Trim(sValue) = "", "", ", ") & "Customer " & sValue2
            sValue2 = Trim(dtHdr.Rows(0).Item("VendorAbbrv"))
            If Trim(sValue2) <> "" Then sValue &= IIf(Trim(sValue) = "", "", ", ") & "Vendor " & sValue2

            If iIntimationType = 9 Then                 ' 9: Close
                sValue2 = "CLOSED"
            ElseIf iIntimationType = 11 Then            ' 11: New Comment Added
                sValue2 = "Have Comments"
            ElseIf iIntimationType = 1 Then             ' 1 - Responsibility Added
                sValue2 = "Under Discussion"
            ElseIf iIntimationType = 0 Then             ' 0 - First Time Responsibility Added, i.e., New Issue Added
                sValue2 = "Created"
            Else : sValue2 = ""
            End If
            sSubject = "{" & Trim(CommonFxn.SystemValues.Item("ProductName")) & "}" _
                & " RE: Quality Issue (" & sValue & ") " & Trim(sValue2) & " - " & "Please Review"
            ' ------------------------------------------------------------------------------
            ' =============================================================================================

            ' ================ Build Mail Body ============================================================
            ' -- Summary Line ---------------------------------------------------
            ' Number
            sValue2 = Trim(dtHdr.Rows(0).Item("QualityIssueNo"))
            If Trim(sValue2) = "" Then sValue2 = FrontObject.removeZeros(dtHdr.Rows(0).Item("pRowID"), 3)
            sBody &= "<p style='font-size: 12px'>Please note that the Quality Issue," _
                & " vide No. <span style='font-weight: bold'>" & Trim(sValue2) & "</span>"

            ' Dated
            sValue = CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("QualityIssueDt"))
            sValue2 = CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("QualityIssueDt"))
            sBody &= " Notified ON <span style='font-weight: bold'>" & sValue & "</span>"
            If Trim(sValue2) <> Trim(sValue) Then sBody &= " Received ON <span style='font-weight: bold'>" & sValue2 & "</span>"
            sBody &= ","

            '' Status
            If iIntimationType = 9 Then                 ' 9: Close
                sBody &= " has been <span style='color: red; font-weight: bold'>CLOSED</span>"
            ElseIf iIntimationType = 11 Then            ' 11: New Comment Added
                sBody &= " has <span style='color: red; font-weight: bold'>New Comments Added</span>"
            ElseIf iIntimationType = 1 Then             ' 1 - Responsibility Added
                sBody &= " has been <span style='color: red; font-weight: bold'>Under Discussion</span>"
            ElseIf iIntimationType = 0 Then             ' 0 - First Time Responsibility Added, i.e., New Issue Added
                sBody &= " has been newly <span style='color: red; font-weight: bold'>Created</span>"
            Else : sValue2 = ""
            End If

            If iIntimationType <> 9 Then sBody &= " and further update will be shared"
            sBody &= ".<br />Please note the details as under:<br /></p>"
            ' -------------------------------------------------------------------

            ' -- Issue Description ----------------------------------------------
            sValue2 = Trim(dtHdr.Rows(0).Item("IssueDescr"))
            If Trim(sValue2) <> "" Then sBody &= "<br><p style='font-size: 12px;'><b>Particulars:</b><br/>&nbsp;&nbsp;" & Trim(sValue2) & "&nbsp;</p>"
            ' -------------------------------------------------------------------

            ' -- Item String ----------------------------------------------------
            sValue = "" : sValue2 = ""
            If Not IsNothing(dtItemDtl) Then
                For iLoop = 0 To dtItemDtl.Rows.Count - 1
                    sValue2 = Trim(dtItemDtl.Rows(iLoop).Item("ItemRef"))
                    If InStr(sValue, sValue2) < 1 Then sValue &= IIf(Trim(sValue) = "", "", "; ") & sValue2
                Next
            End If
            If Trim(sValue) <> "" Then sBody &= "<p style='font-size: 12px'><b>Item:</b> " & Trim(sValue) & "</p>"
            ' -------------------------------------------------------------------

            ' -- PO String ------------------------------------------------------
            sValue = "" : sValue2 = ""
            If Not IsNothing(dtPODtl) Then
                For iLoop = 0 To dtPODtl.Rows.Count - 1
                    sValue2 = Trim(dtPODtl.Rows(iLoop).Item("PONo"))
                    If InStr(sValue, sValue2) < 1 Then sValue &= IIf(Trim(sValue) = "", "", "; ") & sValue2
                Next
            End If
            If Trim(sValue) <> "" Then sBody &= "<p style='font-size: 12px'><b>PO:</b> " & Trim(sValue) & "</p>"
            ' -------------------------------------------------------------------

            ' -- Comment --------------------------------------------------------
            If iIntimationType = 11 And Trim(sCommentString) <> "" Then
                sBody &= "<br><p style='font-size: 12px;'><b>" & CommonFxn.User.Name & " wrote:</b><br/>&nbsp;&nbsp;" & Trim(sCommentString) & "&nbsp;</p>"
            End If
            ' -------------------------------------------------------------------

            ' -- Remarks --------------------------------------------------------
            sValue2 = Trim(dtHdr.Rows(0).Item("Remarks"))
            If Trim(sValue2) <> "" Then sBody &= "<br><p style='font-size: 12px;'><b>Remarks:</b><br/>&nbsp;&nbsp;" & Trim(sValue2) & "&nbsp;</p>"
            ' -------------------------------------------------------------------
            ' =============================================================================================

            ' ================ Send Mail ==================================================================
            ' -- Send Mail's ----------------------------------------------------
            Dim MailObj As New BuyerEaseBH.SendingMails(CommonFxn)
            For iLoop = 0 To dtEmail.Rows.Count - 1
                MailObj.SendMail("", CommonFxn.User.Name, Trim(dtEmail.Rows(iLoop).Item("Email")), sSubject, sBody, sAttachment, True, False)
                '' CommonFxn.ErrObj.ErrorMessage
            Next
            ' -------------------------------------------------------------------
            ' =============================================================================================

            Return True
        End Function
#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.QualityIssueEntry,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('QUALITYISSUEENTRY', QualityIssueEntry, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            ' ---- Header ------------------------------------------------------------
            sbScript.Append(Header_BuildClientSideScript())
            ' ----------------------------------------------------------------------

            ' ---- Team --------------------------------------------------------------
            sbScript.Append(TeamDetails_BuildClientSideScript())
            ' ----------------------------------------------------------------------

            ' ---- Item Ref --------------------------------------------------------
            sbScript.Append(ItemDetails_BuildClientSideScript())
            ' ----------------------------------------------------------------------

            ' ---- PO --------------------------------------------------------------
            sbScript.Append(PODetails_BuildClientSideScript())
            ' ----------------------------------------------------------------------

            ' ---- Comment ----------------------------------------------------------
            sbScript.Append(CommentDetails_BuildClientSideScript())
            ' ----------------------------------------------------------------------

            ' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            ' ----------------------------------------------------------------------

            ' ---- Error Message ---------------------------------------------------
            sbScript.Append("jsShowErrorMessage(GetValueByID('" & lblErrorMsg.ClientID & "','html'), 'spnErrorMsg', '');" & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ---- Page Load -------------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If blnRefresh Then sbScript.Append("SetParentAttributeByID('btnSearchGo', '', 'click', '');" & vbNewLine)
            If intCloseMe = 1 Then
                sbScript.Append("CloseME();" & vbNewLine)
            End If
            If Not Page.IsPostBack Then
                sbScript.Append("   jsSetWindowPosition(760, 550, true); " & vbNewLine)
            End If
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region

    End Class
End Namespace