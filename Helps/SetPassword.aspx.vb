Namespace BuyerEaseBH
    Partial Class SetPassword
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public Dataset As DataSet
        Public dtUserDtl, dtPwd, dtPascheck, dtFormConfig As New DataTable
        Public intSuccess, intDtFormat As Integer
        Public strOptionID, strUserID, strMessage As String
        Public IsPwdExpired As Boolean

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

        Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
            Ajax.Utility.RegisterTypeForAjax(GetType(SetPassword))
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strUserID = Trim(Request("UserID"))
            IsPwdExpired = Val(Request("PwdExpired")) > 0

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("dateformat")) = 2, 2, 1)
            btnSetMyPwd.Attributes.Add("onclick", "return submitMe()")

            ErrorCode2Msg()
            If Not LoadData() Then Response.Redirect(CommonFxn.GErrorPage)
            Me.Title = "Set Password"
        End Sub

        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            dtFormConfig = FrontObject.GetFormConfig("SetPassword")
            BuildClientSideScript()
        End Sub

#Region " Load Data "
        Private Function LoadData() As Boolean
            Dim strQry As String

            ' ==== Get User Details ================================================
            strQry = " Select um.pUserID, um.UserName, um.LoginName, um.Password,um.Password1,um.Password2,um.Password3, " & _
                " ISNULL(um.fCommunityID,'') As fCommunityID, ISNULL(um.fContactID,'') As fContactID, " & _
                " ISNULL(ah.DisplayName,'') As ContactName, Convert(int,ISNULL(ah.AssociateTypeID,'0')) As ContactType, " & _
                " PwdExpired = (Case When um.PwdExpiryDate < getdate() Then 1 Else 0 End), um.GraceLogin " & _
                " From UserMaster um " & _
                " Left Join AssoHeader ah on ah.pRowID = um.fContactID " & _
                " Where um.pUserID = '" & strUserID & "' " & _
                "(select ISNULL(CM.pwdtype1,'0') As pwdtype1, ISNULL(CM.pwdtype2,'0') As pwdtype2, ISNULL(CM.pwdtype3,'0') As pwdtype3, ISNULL(CM.pwdtype4,'0') As pwdtype4 From companyMaster CM)"

            Dataset = CommonFxn.GetData(strQry)
            dtUserDtl = Dataset.Tables(0)
            dtPwd = Dataset.Tables(1)
            If Dataset.Tables(0).Rows.Count < 1 Then Return False
            ' ======================================================================

            dtUserDtl.Rows(0).Item("LoginName") = Trim(CommonFxn.DecrypStr("", dtUserDtl.Rows(0).Item("LoginName"), 50))
            dtUserDtl.Rows(0).Item("Password") = Trim(CommonFxn.DecrypStr(dtUserDtl.Rows(0).Item("LoginName"), dtUserDtl.Rows(0).Item("Password"), 50))

            ' If Password Expired
            If dtUserDtl.Rows(0).Item("PwdExpired") > 0 Then
                ErrorCode2Msg(Format(dtUserDtl.Rows(0).Item("PwdExpired"), "#") _
                    & " of " & CommonFxn.Company.Company.Item("GraceLogin") _
                    & " tries - Please Change the password, which is expired.")
            End If
            Return True
        End Function
#End Region

#Region " Diplay Thank You "
        Public Sub ThankYou()
            Dim sValue As String

            ' ==== Redirect to Dashboard ===========================================
            If IsPwdExpired Then
                sValue = Trim(CommonFxn.User.UserPreferences.Item("DashboardOptionID"))
                If Trim(sValue) <> "" Then
                    Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/DashboardNav.aspx?LinkType=O&LinkID=" & Trim(sValue))
                    Exit Sub
                End If
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/MyDashboard.aspx")

                Exit Sub
            End If
            ' ======================================================================

            Response.Write("<table align='center' width='400' border='0' cellpadding='3' cellspacing='0'>")

            ' Table Header
            Response.Write("<tr><td colspan='3'>&nbsp;</td></tr>")
            Response.Write("<tr style='height: 22px' class='GroupHead'><td colspan='3' align='center'>Password Changed</td></tr>")

            ' User Name
            Response.Write("<tr><td class='GroupBorderLeft'>&nbsp;</td>")
            Response.Write("<td class='NormalJutify'>")
            Response.Write("Dear <strong>" & dtUserDtl.Rows(0).Item("UserName") & "</strong>,")
            Response.Write("<td class='GroupBorderRight'>&nbsp;</td></tr>")
            Response.Write("<tr><td class='GroupBorderLeft'>&nbsp;</td>")
            Response.Write("<td class='NormalJutify'>")
            Response.Write("Your password is changed, you are advised to change your password often. ")
            Response.Write("You should always keep your password personal to you alone.")
            Response.Write("<td class='GroupBorderRight'>&nbsp;</td></tr>")
            Response.Write("<tr><td align='center' valign='top' colspan='3' class='GroupBorderLeft GroupBorderRight GroupBorderBottom'>")
            Response.Write("<table align='center' width='250' border='0' cellpadding='4' cellspacing='0'>")
            ' Thank you
            Response.Write("<tr>")
            Response.Write("<td align='center' colspan='3'>")
            Response.Write("<input name='ThankYou' id='ThankYou' class='InputButtonBorder XXSmall' type='reset' value='Thank You' onclick='CloseME()' style='width: 100px' />")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</table></td></tr>")

            '' ============================================================================================================

            Response.Write("</table>")
        End Sub
#End Region

#Region " Save Data "
        Protected Sub btnSetMyPwd_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSetMyPwd.ServerClick
            Dim strQry As String

            ' === Server-side Validation ========================================================================
            ' --- Authenticate Password ---------------------------------
            If Not CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "011") Then
                If Trim(txtOldPwd.Text) <> dtUserDtl.Rows(0).Item("Password") Then
                    ErrorCode2Msg("Incorrect Old Password!")
                    Exit Sub
                End If
            End If
            '---------- Authenticate Type Of Password ------------------------------ by Anoop


            If dtPwd.Rows(0).Item("pwdtype1") = 1 Then
                Dim matchPass = "^(?=.*[A-Za-z])"
                If txtNewPwd.Text.Trim <> "" Then
                    If Not Regex.IsMatch(txtNewPwd.Text, matchPass) Then
                        ErrorCode2Msg("Kindly Enter atlist one Character..!!")
                        Return
                    End If

                End If
            End If
            If dtPwd.Rows(0).Item("pwdtype2") = 1 Then
                Dim matchPass = "^(?=.*[0-9])"
                If txtNewPwd.Text.Trim <> "" Then
                    If Not Regex.IsMatch(txtNewPwd.Text, matchPass) Then
                        ErrorCode2Msg("Kindly Enter atlist one Number..!!")
                        Return
                    End If

                End If
            End If
            If dtPwd.Rows(0).Item("pwdtype3") = 1 Then
                Dim matchPass = "^(?=.*[a-z])(?=.*[A-Z])"
                If txtNewPwd.Text.Trim <> "" Then
                    If Not Regex.IsMatch(txtNewPwd.Text, matchPass) Then
                        ErrorCode2Msg("Kindly Enter atlist one Upper Case and Lowe Case ..!!")
                        Return
                    End If

                End If
            End If
            If dtPwd.Rows(0).Item("pwdtype4") = 1 Then
                Dim matchPass = "^(?=.*[#^*$@$!%*?&])"
                If txtNewPwd.Text.Trim <> "" Then
                    If Not Regex.IsMatch(txtNewPwd.Text, matchPass) Then
                        ErrorCode2Msg("Kindly Used atlist one Special Character..!! ")
                        Return
                    End If

                End If
            End If

            ' -----------------------------------------------------------
            ' ===================================================================================================

            ' --- Update Password ----------------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("DB connectivity failed!")
                Exit Sub
            End If
            strQry = "Update UserMaster Set Password1 = Password2, Password2 = Password3, Password3 = '" & Replace(CommonFxn.EncrypStr(LCase(dtUserDtl.Rows(0).Item("LoginName")), Trim(txtNewPwd.Text), 50), "'", "''") & "', Password = '" & Replace(CommonFxn.EncrypStr(LCase(dtUserDtl.Rows(0).Item("LoginName")), Trim(txtNewPwd.Text), 50), "'", "''") & "', "
            If CommonFxn.Company.Company.Item("PwdExpiryDays") > 0 Then
                strQry &= " PwdExpiryDate = DateAdd(d, " & IIf(strUserID = CommonFxn.User.ID, CommonFxn.Company.Company.Item("PwdExpiryDays"), 0) & ", getdate()), "
            Else
                strQry &= " PwdExpiryDate = Null, "
            End If
            strQry &= " GraceLogin=0, recUser='" & CommonFxn.User.ID & "', recPwdDt=getdate() " & _
                " Where pUserID='" & Trim(strUserID) & "' "

            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg("Password could not be changed!")
                Exit Sub
            End If

            '------------------ Password Check----------------------------- by Anoop ----------------------
            strQry = "Select Password,ISNULL(Password1,'0') as Password1, ISNULL(Password2,'0') as Password2, ISNULL(Password3,'0')as Password3 from UserMaster Where pUserID='" & Trim(strUserID) & "'"
            Dataset = CommonFxn.GetData(strQry)
            dtPascheck = Dataset.Tables(0)
            If dtPwd.Rows(0).Item("pwdtype1") OrElse dtPwd.Rows(0).Item("pwdtype2") OrElse dtPwd.Rows(0).Item("pwdtype3") OrElse dtPwd.Rows(0).Item("pwdtype1") > 0 Then
                If dtPascheck.Rows(0).Item("Password") = dtPascheck.Rows(0).Item("Password1") OrElse dtPascheck.Rows(0).Item("Password") = dtPascheck.Rows(0).Item("Password2") Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("This Password is already Entered, Try New One  !!")
                    Exit Sub
                End If
            End If
            '-----------------------------------------------------------------------------------------------
            ' -----------------------------------------------------------
            CommonFxn.ExecuteQuery("Commit Tran")
            ErrorCode2Msg("Password is changed.")
            intSuccess = 1
            If strUserID = CommonFxn.User.ID And CommonFxn.User.UserPreferences.Item("PasswordExpired") = 1 Then
                FrontObject.SetCollection(CommonFxn.User.UserPreferences, "0", "PasswordExpired")
                Session("CommonFxn") = CommonFxn
            End If

        End Sub
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
#End Region

#Region " Client Side Script"
        Private Sub BuildClientSideScript()
            Dim sbScript As New System.Text.StringBuilder
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)

            ' -------- Validate Password ---------------------------------------
            sbScript.Append("function submitMe() {" & vbNewLine)
            sbScript.Append("   var oPwd, oPwd2;" & vbNewLine)
            sbScript.Append("   oPwd = document.getElementById('" & txtNewPwd.ClientID & "');" & vbNewLine)
            sbScript.Append("   oPwd2 = document.getElementById('" & txtRePwd.ClientID & "');" & vbNewLine)
            sbScript.Append("   if(oPwd == null || oPwd2 == null) return false;" & vbNewLine)

            sbScript.Append("   if(IsBlank(oPwd.value)) {" & vbNewLine)
            sbScript.Append("       alert('Please specify a password!'); //'" & vbNewLine)
            sbScript.Append("       oPwd.focus();		" & vbNewLine)
            sbScript.Append("       return false;" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)

            sbScript.Append("   if(oPwd.value != oPwd2.value) {" & vbNewLine)
            sbScript.Append("       alert('Password must match. Incorrect password!\n\nPlease confirm it again.'); //'" & vbNewLine)
            sbScript.Append("       oPwd2.focus();" & vbNewLine)
            sbScript.Append("       return false;" & vbNewLine)
            sbScript.Append("   }	" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ------------------------------------------------------------------

            ' -------- Open User Entry -----------------------------------------
            sbScript.Append("function OpenUserEntry() {" & vbNewLine)
            sbScript.Append("   window.location='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/UserMaster/UserEntry.aspx?OptionID=" & strOptionID & "&UserID=" & strUserID & "';" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ------------------------------------------------------------------

            ' -------- On Page Load --------------------------------------------
            sbScript.Append("function jsContentPageLoad() {" & vbNewLine)
            If (Not Page.IsPostBack) AndAlso (Not IsPwdExpired) Then
                sbScript.Append("   jsSetWindowPosition(560, 480, true); " & vbNewLine)
            End If
            sbScript.Append("   var oPwd = document.getElementById('" & txtOldPwd.ClientID & "');" & vbNewLine)
            sbScript.Append("   if(oPwd == null) oPwd = document.getElementById('" & txtNewPwd.ClientID & "');" & vbNewLine)
            sbScript.Append("   if(oPwd != null) oPwd.focus();" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ------------------------------------------------------------------

            sbScript.Append("</script>" & vbNewLine)
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region

    End Class
End Namespace
