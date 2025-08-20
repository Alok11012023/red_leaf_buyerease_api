Namespace BuyerEaseBH

    Partial Class UserMaster
        Inherits System.Web.UI.Page

        Public DataSet As DataSet
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As BuyerEaseBH.FrontCommon
        Public dtUsers As DataTable

        Public strOptionID, strpRowID, strContactID, strCommunityID, strRemoveStatus As String
        Public intPageSize, intSelectedPage, intTotalPages, intTotalLicensesUsed, intTotalLicensesBought, intOpenMode As Integer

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
            'Put user code to initialize the page here

            CommonFxn = Session("CommonFxn")
            FrontObject = New BuyerEaseBH.FrontCommon(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            intOpenMode = Request("OpenMode")
            strOptionID = Trim(Request("OptionID"))
            strpRowID = Trim(Request("pRowID"))
            strCommunityID = Trim(Request("CommunityID"))
            strContactID = Trim(Request("ContactID"))

            If Trim(Request("hdLoadUserID")) <> "" Then strpRowID = Trim(Request("hdLoadUserID"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            If Trim(CommonFxn.User.ContactID) <> "" Then strContactID = Trim(CommonFxn.User.ContactID)
            If Trim(CommonFxn.User.AssoContactID) <> "" Then strCommunityID = Trim(CommonFxn.User.AssoContactID)

            ' ----- Work on Paging --------------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' -----------------------------------------------------------------

            If Not Page.IsPostBack Then FillUserType()

            FillUserList()
            btnProcess.Visible = CommonFxn.User.IsAdmin And CommonFxn.User.ContactType < 1
            Me.Title = IIf(Trim(CommonFxn.User.ContactName) = "", "", Trim(CommonFxn.User.ContactName) & " - ") & "User Profile"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Private Sub BtnSearchGo_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles BtnSearchGo.ServerClick, cboUserType.SelectedIndexChanged
            intSelectedPage = 0
        End Sub
        Private Sub btnProcess_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnProcess.ServerClick
            CommonFxn.User.ProcessUserOptions()
        End Sub

        Private Sub FillUserType()
            cboUserType.Items.Clear()
            If CommonFxn.User.ContactType < 1 Then
                FrontObject.Add2DropDown(cboUserType, "Employee", "0")
            End If

            If CommonFxn.ApplicationValues.Item("NoOfCustomers") >= 0 And InStr("__0__1__", "_" & CommonFxn.User.ContactType & "_") > 0 Then
                FrontObject.Add2DropDown(cboUserType, "Customer", "1")
            End If
            If CommonFxn.ApplicationValues.Item("NoOfVendors") >= 0 And InStr("__0__2__", "_" & CommonFxn.User.ContactType & "_") > 0 Then
                FrontObject.Add2DropDown(cboUserType, "Vendor", "2")
            End If
            If CommonFxn.ApplicationValues.Item("NoOfLiasionAgencies") >= 0 And InStr("__0__21__", "_" & CommonFxn.User.ContactType & "_") > 0 Then
                FrontObject.Add2DropDown(cboUserType, "Liasion Agencies", "21")
            End If
            cboUserType.Visible = cboUserType.Items.Count > 1
        End Sub
        Private Sub FillUserList(Optional ByVal strUserRange As String = "")
            Dim strQrys As String

            ' -- Get User License Information --------------------------------------
            intTotalLicensesBought = CommonFxn.User.LoadLicenseAllocated(Val(cboUserType.SelectedValue))
            intTotalLicensesUsed = CommonFxn.User.LoadLicenseConsumed(Val(cboUserType.SelectedValue))
            ' ----------------------------------------------------------------------

            ' --- Load User List ----------------------------------------------
            strQrys = " Select um.pUserID, um.LoginName, um.UserName, um.Desg, um.IsAdmin, um.recEnable, " & _
                " um.Address, um.City, um.Zip, um.State, ISNULL(GdC.Maindescr,'') as Country, " & _
                " um.PhoneNo1, um.PhoneNo2, um.PhoneNo3, um.Fax, um.Email, um.WebUrl, um.LeaseTill, " & _
                " Convert(int,ISNULL(ah.AssociateTypeID,'0')) As ContactType, " & _
                " ISNULL(um.fContactID, '') as fContactID, ISNULL(ah.DisplayName,'') As ContactName, " & _
                " ISNULL(um.fCommunityID, '') as fCommunityID, ISNULL(ac.DisplayName,'') As AssoContactName " & _
                " From UserMaster um " & _
                " Left Join gdCountry gdC On gdC.pGenRowID = um.CountryID " & _
                " Left Join AssoHeader ah On ah.pRowID = um.fContactID " & _
                " Left Join AssoContact ac on ac.AssoID = ah.pRowID And ac.pRowID = um.fCommunityID " & _
                " Where 1=1 "

            If CommonFxn.User.ContactType > 0 Then strQrys &= " And um.pUserID = '" & CommonFxn.User.ID & "' "
            If Trim(strUserRange) <> "" Then strQrys &= " And um.pUserID in (" & strUserRange & ") "
            If Trim(txtSearch.Value) <> "" Then
                strQrys &= " And ( um.UserName like '" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    "   Or um.Desg like '" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    "   Or um.Address like '" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    "   Or um.City like '" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    "   Or um.Zip like '" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    "   Or um.State like '" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    "   Or GdC.Maindescr like '" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    "   Or um.PhoneNo1 like '" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    "   Or um.PhoneNo2 like '" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    "   Or um.PhoneNo3 like '" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    "   Or um.Fax like '" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    "   Or um.WebUrl like '" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    "   Or um.Email like '" & Replace(Trim(txtSearch.Value), "'", "''") & "%') "
            End If
            If Val(cboUserType.SelectedValue) > 0 Then
                strQrys &= " And um.fContactID is not null And Convert(int,ah.AssociateTypeID) = " & Val(cboUserType.SelectedValue) & " "
            Else
                strQrys &= " And um.fContactID is null "
            End If
            strQrys &= " Order By UserName "
            ' -----------------------------------------------------------------

            DataSet = CommonFxn.GetData(strQrys)
            dtUsers = DataSet.Tables(0)

            ' --- To Compute Total Number of Pages ----------------------------
            Dim intRemainder As Integer
            intRemainder = 0
            intTotalPages = System.Math.DivRem(dtUsers.Rows.Count, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' -----------------------------------------------------------------
        End Sub
#End Region

#Region " Delete, Disable, Enable "
        Private Sub btnBulkUpdate_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnBulkUpdate.ServerClick
            Dim i, iAction, intJobDone As Int16
            Dim strQry, arrCheck(), arrChk() As String
            If Trim(Request("hdBulkActionParameter")) = "" Then Exit Sub

            iAction = Val(Request("hdBulkActionType"))
            arrCheck = Split(Trim(Request("hdBulkActionParameter")), "~")

            For i = 0 To arrCheck.Length - 1
                arrChk = Split(arrCheck(i), "|")
                If Trim(arrChk(0)) = "" Or arrChk.Length < 2 Then Continue For

                intJobDone = CommonFxn.ExecuteQuery("Begin Tran")
                If iAction = 7 Then
                    If intJobDone >= 0 Then
                        intJobDone = IIf(CommonFxn.CheckForeignKey("UserMaster", "", arrChk(0)), -1, 0)
                    End If
                    If intJobDone >= 0 Then
                        strQry = "Delete From UserRight Where UserID = '" & arrChk(0) & "' "
                        intJobDone = CommonFxn.ExecuteQuery(strQry)
                    End If
                    If intJobDone >= 0 Then
                        strQry = "Delete from  UserMaster where pUserID = '" & arrChk(0) & "'"
                        intJobDone = CommonFxn.ExecuteQuery(strQry)
                    End If
                ElseIf iAction = 1 Or iAction = 2 Then      '' 1 - Disable; 2 - Enable
                    If iAction = 1 Or intTotalLicensesUsed < intTotalLicensesBought Or intTotalLicensesBought = 0 Then
                        strQry = "Update UserMaster SET recEnable = " & (iAction - 1) & " " & _
                            " WHERE pUserID = '" & arrChk(0) & "' "
                        intJobDone = CommonFxn.ExecuteQuery(strQry, arrChk(0), IIf(iAction < 2, "Disabled", "Enabled"), "User Master")
                        If intJobDone >= 0 AndAlso iAction = 2 Then
                            intTotalLicensesUsed = CommonFxn.User.LoadLicenseConsumed(Val(cboUserType.SelectedValue))
                        End If
                    Else : intJobDone = -1
                    End If
                End If

                If intJobDone >= 0 Then
                    CommonFxn.ExecuteQuery("Commit Tran")
                Else : CommonFxn.ExecuteQuery("Rollback Tran")
                End If

                strRemoveStatus = strRemoveStatus & IIf(strRemoveStatus <> "", "|", "") _
                    & IIf(intJobDone >= 0, 1, 0) & "`" & arrChk(1)
            Next
            FillUserList()
        End Sub
#End Region

        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJSX", CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScriptsX.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOverJS", CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")

            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('USERMASTER', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)

            ' --------- Global Variable Intialization for C1 Wondow Object ----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            ' -----------------------------------------------------------------------

            ' --------- Bulk Action -------------------------------------------------
            sbScript.Append("function BulkAction(iAction, sAction) {" & vbNewLine)
            sbScript.Append("   var iLen, str = '';" & vbNewLine)
            sbScript.Append("   iLen = getInteger(GetValueByID('hdUsersCount'));" & vbNewLine)

            sbScript.Append("   for( i = 0; i < iLen; i++) {" & vbNewLine)
            sbScript.Append("       if(GetValueByID('chkname_' + i, 'chk')){" & vbNewLine)
            sbScript.Append("           str += (IsBlank(str) ? '' : '~') + GetValueByID('chkname_' + i);" & vbNewLine)
            sbScript.Append("       }" & vbNewLine)
            sbScript.Append("   } // for " & vbNewLine)

            sbScript.Append("   if(IsBlank(str)) { " & vbNewLine)
            sbScript.Append("       alert('Please select at least ONE user.'); return; " & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("   if(!confirm('Are you sure to ' + sAction + ' the selected user(s)?')) return;" & vbNewLine)

            sbScript.Append("   SetValueByID('hdBulkActionType', '', iAction);" & vbNewLine)
            sbScript.Append("   SetValueByID('hdBulkActionParameter', '', str);" & vbNewLine)
            sbScript.Append("   SetAttributeByID('" & btnBulkUpdate.ClientID & "', '', 'click', '');" & vbNewLine)
            sbScript.Append("   return;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' -----------------------------------------------------------------------

            ' ---- On Page Load -----------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If Not Page.IsPostBack And intOpenMode <> 1 Then
                sbScript.Append("   jsSetWindowPosition(screen.availWidth - 40, screen.availHeight - 100, true);" & vbNewLine)
            End If
            If Trim(strRemoveStatus) <> "" Then
                sbScript.Append("   setTimeout('jsShowRemoveList(" & Chr(34) & FrontObject.FixURL(Trim(strRemoveStatus), False) & Chr(34) & ")', 500);" & vbNewLine)
            End If

            sbScript.Append("}" & vbNewLine)
            ' -----------------------------------------------------------------------
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
    End Class

End Namespace
