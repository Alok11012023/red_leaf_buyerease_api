Imports CommonLayer


Namespace BuyerEaseBH
    Partial Class LoginPage
        Inherits System.Web.UI.Page
        Private Licence As LicenceDLL.Licence
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Private usUserSession As UserSession
        Public strUserParam, strLoginID, strPwd, strQry, sValue, strVendorLoginID, strCustomerLoginID, strVendorPwd, strCustomerPwd As String
        Public blnCheckCuncurreny, blnChooseDashboard As Boolean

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
            Ajax.Utility.RegisterTypeForAjax(GetType(LoginPage))
            CommonFxn = Session("CommonFxn")

            ' ------------------------ Code is added for checking that if license is expired then throws error message done by AMIT TIWARI On 18-Mar-2015 -----------------------------
            If CommonFxn.ErrObj.id = 105 Then
                Session("Error") = CommonFxn.PErrorMessage
                Response.Redirect(CommonFxn.GErrorPage)
            End If
            ' ---------------------------------------------------------------------------- End -----------------------------------------------------------------------------------------
            '=============Added by vinay=============================================
            ' If System.Diagnostics.Process.GetProcessesByName("ValidatorUpdator").Length = 0 Then
            'Response.Redirect(CommonFxn.GErrorPage)
            ' End If
            If Val(Request("HdnLogin")) = 1 Then
                SetLogin()
            End If

            '============================================================================
            FrontObject = New FrontCommon(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)
            Me.Title = "Welcome to " & Trim(CommonFxn.SystemValues.Item("ProductName")) & " - a Tool to simplify buying process"


            strUserParam = Trim(Request("param"))

            '---------------- Time Diff ---------------------------------
            If CommonFxn.User.TimeDiff = 0 And Val(Request("TimeDiff")) <> 0 Then
                CommonFxn.User.TimeDiff = Val(Request("TimeDiff"))
                Session("CommonFxn") = CommonFxn
            End If
            '------------------------------------------------------------

            '---------------- Screen Type -------------------------------
            If CommonFxn.User.ScreenType = 0 And Val(Request("ScreenType")) <> 0 Then
                CommonFxn.User.ScreenType = Val(Request("ScreenType"))
                Session("CommonFxn") = CommonFxn
            End If
            '------------------------------------------------------------

            '---------------- Browser -----------------------------------
            If CommonFxn.User.Browser = "" And Request("Browser") <> "" Then
                CommonFxn.User.Browser = Request("Browser")
                Session("CommonFxn") = CommonFxn
            End If
            '------------------------------------------------------------

            '---------------- OS Type -----------------------------------
            If CommonFxn.User.OsName = "" And Request("OS") <> "" Then
                CommonFxn.User.OsName = Request("OS")
                Session("CommonFxn") = CommonFxn
            End If
            '------------------------------------------------------------
        End Sub

        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#End Region

#Region " Get Time Zone Details "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function SaveTimeZones(ByVal intTimeZone As Int16, ByVal strTimeZoneID As String) As Int16
            FrontObject = New FrontCommon(HttpContext.Current.Session("CommonFxn"))
            Return FrontObject.SaveTimeZones(intTimeZone, strTimeZoneID)
        End Function
#End Region
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function Setsession() As Integer
            'If value = 0 Then
            CommonFxn.UserSession_Set(1)
            CommonFxn.ErrObj.id = 0
            Session("CommonFxn") = CommonFxn
            FrontObject = New FrontCommon(HttpContext.Current.Session("CommonFxn"))
            'Response.Redirect("MyDashboard.aspx")
            'End If

            Return 0
        End Function
#Region " Login "
        Public Sub LogMeInLayout()
            ' If Not CommonFxn.User.LoggedIn Then Exit Sub
            ' If CommonFxn.ErrObj.id > 0 Then If CommonFxn.ErrObj.id <= 2000 Or CommonFxn.ErrObj.id >= 2100 Then Exit Sub
            Dim strValue, strCenterColumnWidth As String

            strCenterColumnWidth = "280"

            'Response.Write("<table border='0' cellpadding='0' cellspacing='0' id='login' style='width:34%;float:left;margin-right:5px;'>")
            Response.Write("<table border='0' cellpadding='0' cellspacing='0' id='login'>")
            Response.Write("<tr>")
            Response.Write("<td width='30' height='30' class='GroupHead'>&nbsp;</td>") ' <img src='sysImages/HomeImages/link-leftblue.gif' width='30' height='20' />
            Response.Write("<td width='" & strCenterColumnWidth & "' align='center' class='GroupHead Normal'>CORPORATE LOGIN</td>")
            Response.Write("<td width='30' class='GroupHead' align='right'>&nbsp;</td>") '<img src='sysImages/HomeImages/link-rightblue.gif' width='30' height='20' />
            Response.Write("</tr>")
            Response.Write("<tr><td align='center' colspan='3' class='GroupBorderRight GroupBorderLeft FourPX'>&nbsp;</td></tr>")

            ' Do not show payment outstanding message - by mohit on 22 Jan 2016
            If CommonFxn.GetValidationValue(100) <> 1 Then
                '' -- Show Error Message - if Payment is outstanding -----------------------
                If CommonFxn.ErrObj.id = 104 And Trim(CommonFxn.PErrorMessage) <> "" Then
                    Response.Write("<tr><td class='GroupBorderLeft'>&nbsp;</td>")
                    Response.Write("<td width='" & strCenterColumnWidth & "' Wrap align=Left class='ErrorMessage'><div align='justify'>" & Trim(Replace(Replace(CommonFxn.PErrorMessage, Chr(10), ""), Chr(13), "<br />")) & "</div></td>")
                    Response.Write("<td class='GroupBorderRight'>&nbsp;</td></tr>")
                End If
            End If

            '' -- Show Error Message - Normally if Login Failed ------------------------
            If CommonFxn.GetValidationValue(100) = 1 AndAlso CommonFxn.ErrObj.id = 104 Then
                ' Do not show error msg
            Else
                If Trim(CommonFxn.ErrObj.Message) <> "" Then
                    Response.Write("<tr><td class='GroupBorderLeft'>&nbsp;</td>")
                    Response.Write("<td width='" & strCenterColumnWidth & "' Wrap align=Left class='ErrorMessage'>" & Trim(CommonFxn.ErrObj.Message) & "</td>")
                    Response.Write("<td class='GroupBorderRight'>&nbsp;</td></tr>")
                End If
            End If
            'If Trim(CommonFxn.ErrObj.ErrorMessage) <> "" Then
            '    Response.Write("<tr><td class='GroupBorderLeft'>&nbsp;</td>")
            '    Response.Write("<td width='" & strCenterColumnWidth & "' Wrap align=Left class='ErrorMessage'>" & Trim(CommonFxn.ErrObj.ErrorMessage) & "</td>")
            '    Response.Write("<td class='GroupBorderRight'>&nbsp;</td></tr>")
            'End If
            '' -------------------------------------------------------------------------

            '' -- Show Message ---------------------------------------------------------
            strValue = "If you are a registered user, please login to use " & _
                " " & Trim(CommonFxn.SystemValues.Item("ProductName")) & ". If you have not yet registered, you are " & _
                " requested to contact System Administrator."
            Response.Write("<tr><td class='GroupBorderLeft'>&nbsp;</td>")
            Response.Write("<td width='" & strCenterColumnWidth & "' Wrap class='NormalJutify'>" & strValue & "</td>")
            Response.Write("<td class='GroupBorderRight'>&nbsp;</td></tr>")
            Response.Write("<tr><td align='center' colspan='3' class='GroupBorderRight GroupBorderLeft FourPX'>&nbsp;</td></tr>")
            '' -------------------------------------------------------------------------

            Response.Write("<tr>")
            Response.Write("<td colspan='3' class='GroupBorderRight GroupBorderLeft GroupBorderBottom'>")
            Response.Write("<table width='100%' border='0' cellspacing='0' cellpadding='3'>")

            Response.Write("<tr>")
            Response.Write("<td align='Right' class='questext'>&nbsp;User ID</td>")
            Response.Write("<td align='left'>")
            Response.Write("<input id='txtLogin' name='txtLogin' type='text' class='InputText' style='width: 110px' maxlength=50 value='" & strLoginID & "'>&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<tr>")
            Response.Write("<td align='Right' class='questext'>&nbsp;Password</td>")
            Response.Write("<td align='left'>")
            Response.Write("<input id='txtPassword' name='txtPassword' type='password' class='InputText' style='width: 110px' maxlength=50>&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")

            Response.Write("<tr>")
            Response.Write("<td align='Right' class='questext'></td>")
            Response.Write("<td align='left' class='questext'>")
            Response.Write("<input type='checkBox' id='chkTerms' name='chkTerms' checked>&nbsp;<a class='questions' href='javascript:LoadLink(78)'>I agree to the terms of service</a>")
            Response.Write("</td>")
            Response.Write("</tr>")

            Response.Write("<tr>")
            Response.Write("<td align='left'>&nbsp;</td>")
            Response.Write("<td align='Left' >")

            Response.Write("<input name='btnLogMeIn' id='btnLogMeIn' class='InputButtonBorder XXSmall' type='button' value='Login' accessKey='L' style='width:45px' onclick='LoginFx(7)'>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</table>")
            Response.Write("</td>")
            Response.Write("</tr>")

            '' -- Talk About Forgotten Password ----------------------------------------
            If Trim(CommonFxn.ErrObj.Message) <> "" Then
                Response.Write("<tr><td align='center' colspan='3' class='GroupBorderRight GroupBorderLeft'>&nbsp;</td></tr>")

                Response.Write("<tr><td class='GroupBorderLeft'>&nbsp;</td>")
                Response.Write("<td align='Left' class='questext SmallCaps Bold'>Forgotten Password</A></td>")
                Response.Write("<td class='GroupBorderRight'>&nbsp;</td></tr>")

                strValue = "If you have forgotten your password, please provide " & _
                    "your user id (or your email address) in the area above " & _
                    "designated as <strong>User ID</strong> and click here to retrieve your " & _
                    "<a class='AncHomePage' href='javascript:LoginFx(8)'>Password</a>.<br /><br />" & _
                    "We shall send your login details to the email address that we have on file for you."

                Response.Write("<tr><td class='GroupBorderLeft'>&nbsp;</td>")
                Response.Write("<td width='" & strCenterColumnWidth & "' Wrap class='NormalJutify'>" & strValue & "</td>")
                Response.Write("<td class='GroupBorderRight'>&nbsp;</td></tr>")

                Response.Write("<tr><td align='center' colspan='3' class='GroupBorderRight GroupBorderLeft GroupBorderBottom FourPX'>&nbsp;</td></tr>")
            End If
            '' -------------------------------------------------------------------------
            Response.Write("</table>")

        End Sub
        Private Sub btnLogon_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnLogon.ServerClick
            Dim strLogin, strPassword As String
            strLoginID = Trim(Request("txtLogin"))
            strPwd = Trim(Request("txtPassword"))

            ' -- Check if Blank -------------------------------------------
            If Trim(strLoginID) = "" Then
                CommonFxn.ErrObj.id = 2001
                Session("CommonFxn") = CommonFxn
                Exit Sub
            End If
            ' -------------------------------------------------------------           

            ' -- Validate Credentials -------------------------------------
            ' CommonFxn.User.ProcessUserOptions()
            strLogin = CommonFxn.EncrypStr("", LCase(strLoginID), 50)
            ' strPassword = CommonFxn.EncrypStr(LCase(strLoginID), LCase(strPwd), 50) comment by rajeev on 19-06-2018 because in upper case password not able to login.
            strPassword = CommonFxn.EncrypStr(LCase(strLoginID), strPwd, 50)
            If Not CommonFxn.User.OnLogon(strLogin, strPassword, Request.UserHostAddress) Then
                'If CommonFxn.ErrObj.id = 2011 Then
                '    Session("Error") = CommonFxn.User.LogonMessage
                '    Response.Redirect(CommonFxn.GErrorPage)
                'End If
                Exit Sub
            End If
            ' -------------------------------------------------------------           

            ' -- Check if already logged-in -------------------------------
            Try
                If Val(CommonFxn.GetValidationValue(30)) < 1 AndAlso Not CommonFxn.UserSession_Set(0) Then
                    blnCheckCuncurreny = True
                Else
                    blnCheckCuncurreny = False
                    'Response.Redirect("Prompt2ForceLogOn.aspx")
                    ' Exit Sub
                End If
            Catch ex As Exception
                blnCheckCuncurreny = False

            End Try
            ' -------------------------------------------------------------           
            ' -- Set Environment ------------------------------------------
            'CommonFxn.UserSession_Set(7)
            ' CommonFxn.ErrObj.id = 0
            '  Session("CommonFxn") = CommonFxn
            ' -------------------------------------------------------------   
            If Not blnCheckCuncurreny Then
                CommonFxn.UserSession_Set(1)
                CommonFxn.ErrObj.id = 0
                Session("CommonFxn") = CommonFxn

                ' -- Check if Password Expired --------------------------------
                If CommonFxn.User.UserPreferences.Item("PasswordExpired") > 0 Then           ' Redirect to Set Password
                    Response.Redirect("Helps/SetPassword.aspx?OptionID=&UserID=" & CommonFxn.User.ID & "&PwdExpired=1")
                    Exit Sub
                End If
                ' -------------------------------------------------------------           

                '==============================================================
                '' -- Redirect to Redirect URL if any -------------------------
                If (Not IsNothing(Session("RedirectURL"))) Then
                    Dim url = Session("RedirectURL")
                    Session("RedirectURL") = Nothing
                    Response.Redirect(url)
                End If

                '' -- Redirect to Dashboard ------------------------------------
                sValue = Trim(CommonFxn.User.UserPreferences.Item("DashboardOptionID"))
                If Trim(sValue) <> "" Then
                    Response.Redirect("DashboardNav.aspx?LinkType=O&LinkID=" & Trim(sValue))            ' Redirect to User Home 
                    Exit Sub
                End If


                ' Ask for Dashboard View to Choose
                If CBool(Trim(CommonFxn.User.UserPreferences.Item("DashboardViewAlert"))) Then
                    blnChooseDashboard = True
                Else
                    Response.Redirect("MyDashboard.aspx")            ' Redirect to BuyerEase Home 
                End If
                ' '' ------------------------------------------------------------- 

            End If
        End Sub
        Public Sub SetLogin()
            CommonFxn.UserSession_Set(1)
            CommonFxn.ErrObj.id = 0
            Session("CommonFxn") = CommonFxn

            ' -- Check if Password Expired --------------------------------
            If CommonFxn.User.UserPreferences.Item("PasswordExpired") > 0 Then           ' Redirect to Set Password
                Response.Redirect("Helps/SetPassword.aspx?OptionID=&UserID=" & CommonFxn.User.ID & "&PwdExpired=1")
                Exit Sub
            End If
            ' -------------------------------------------------------------           

            '==============================================================
            '' -- Redirect to Dashboard ------------------------------------
            sValue = Trim(CommonFxn.User.UserPreferences.Item("DashboardOptionID"))
            If Trim(sValue) <> "" Then
                If Trim(sValue) = "301003000" Then
                    Response.Redirect("NewDashboard.aspx")                                              ' Redirect to New Dashboard
                Else
                    Response.Redirect("DashboardNav.aspx?LinkType=O&LinkID=" & Trim(sValue))            ' Redirect to User Home 
                End If
                Exit Sub
            End If
            Response.Redirect("MyDashboard.aspx")            ' Redirect to BuyerEase Home 
            ' '' ------------------------------------------------------------- 
        End Sub
        Private Function SetSessionValues() As Boolean
            Dim colAllUsers As New Collection
            Dim objSession As Object

            ' -- Get Application Value ------------------------------------
            colAllUsers = HttpContext.Current.Application("UserList" & Format(CommonFxn.User.ContactType, "00"))
            If IsNothing(colAllUsers) Then colAllUsers = New Collection
            ' -------------------------------------------------------------

            ' -- Check if already logged-in -------------------------------
            Try
                objSession = colAllUsers.Item(CommonFxn.User.ID)
                HttpContext.GetGlobalResourceObject("HttpContext.Current.Session", objSession)
                Try
                    DirectCast(objSession, HttpSessionState).Abandon()
                Catch ex As Exception
                End Try
            Catch ex As Exception
                colAllUsers.Add(HttpContext.Current.Session.SessionID, CommonFxn.User.ID)
            End Try
            HttpContext.Current.Application("UserList" & Format(CommonFxn.User.ContactType, "00")) = colAllUsers
            ' -------------------------------------------------------------

            ' -- Check No. of Users Logged-in -----------------------------
            Dim intUser As Integer
            intUser = CommonFxn.User.LoadLicenseAllocated(CommonFxn.User.ContactType)
            If intUser > 0 And intUser <= colAllUsers.Count Then
                Session("Error") = Format(colAllUsers.Count, "##,##0") & " of " & Format(intUser, "##,##0") & " license(s) are already in use." & vbNewLine & vbNewLine _
                        & "Cannot Login at the moment" & vbNewLine & "You may try a little later."
                FrontObject.LogmeOUT(True)
                Return False
            End If
            ' -------------------------------------------------------------

            Return True
        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.ReadWrite)> _
        Public Function ChangeDashboardView(ByVal int0DashboardView As Int16, ByVal showAlert As Int16) As Integer
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            ChangeDashboardView = IIf(CommonFxn.User.DashboardView = int0DashboardView, 1, 0)
            CommonFxn.User.DashboardView = int0DashboardView

            'Different CSS For Different DashBoard-----------------By Deepak(31 Dec 2014)
            CommonFxn.User.CommunityStyleSheet = IIf(int0DashboardView > 0, CommonFxn.User.StyleSheetWebPath & "/Styles1.css", CommonFxn.User.StyleSheetWebPath & "/Styles.css")
            'Different CSS For Different DashBoard-----------------By Deepak(31 Dec 2014)

            CommonFxn.ExecuteQuery("Update UserMaster set DashboardView = " & int0DashboardView & ", DashboardViewAlert = " & 1 - showAlert & " " & _
                                   " Where pUserID = '" & CommonFxn.User.ID & "' ")
            HttpContext.Current.Session("CommonFxn") = CommonFxn
        End Function
        Private Sub btnGetPwd_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnGetPwd.ServerClick
            Dim strLogin, strUserID As String

            strLoginID = Trim(Request("txtLogin"))
            strLogin = CommonFxn.EncrypStr("", LCase(strLoginID), 50)
            strUserID = FrontObject.RetrieveInfo("UserMaster", " LoginName = '" & Replace(strLogin, "'", "''") & "' Or Upper(LTrim(RTrim(Email))) = '" & UCase(Trim(Replace(strLoginID, "'", "''"))) & "' ", "pUserID")

            If Trim(strUserID) = "" Then
                CommonFxn.ErrObj.id = 2006
                Exit Sub
            End If

            Dim MailObject As New SendingMails(CommonFxn)

            If Not MailObject.SendForgottenPasswordMail(strUserID) Then
                CommonFxn.ErrObj.id = 2006
                Exit Sub
            End If
            CommonFxn.ErrObj.id = 2007
        End Sub

#End Region



#Region " Vendor Login "
        Public Sub LogMeInLayoutVender()
            ' If Not CommonFxn.User.LoggedIn Then Exit Sub
            ' If CommonFxn.ErrObj.id > 0 Then If CommonFxn.ErrObj.id <= 2000 Or CommonFxn.ErrObj.id >= 2100 Then Exit Sub
            Dim strValue, strCenterColumnWidth As String

            strCenterColumnWidth = "280"

            Response.Write("<table border='0' cellpadding='0' cellspacing='0' id='login' style='width:30%;float:left;margin-right:5px;'>")
            Response.Write("<tr>")
            Response.Write("<td width='13' height='30' class='GroupHead'>&nbsp;</td>") ' <img src='sysImages/HomeImages/link-leftblue.gif' width='30' height='20' />
            Response.Write("<td width='" & strCenterColumnWidth & "' align='center' class='GroupHead Normal'>VENDOR LOGIN</td>")
            Response.Write("<td width='13' class='GroupHead' align='right'>&nbsp;</td>") '<img src='sysImages/HomeImages/link-rightblue.gif' width='30' height='20' />
            Response.Write("</tr>")
            Response.Write("<tr><td align='center' colspan='3' class='GroupBorderRight GroupBorderLeft FourPX'>&nbsp;</td></tr>")

            ' Do not show payment outstanding message - by mohit on 22 Jan 2016
            If CommonFxn.GetValidationValue(100) <> 1 Then
                '' -- Show Error Message - if Payment is outstanding -----------------------
                If CommonFxn.ErrObj.id = 104 And Trim(CommonFxn.PErrorMessage) <> "" Then
                    Response.Write("<tr><td class='GroupBorderLeft'>&nbsp;</td>")
                    Response.Write("<td width='" & strCenterColumnWidth & "' Wrap align=Left class='ErrorMessage'><div align='justify'>" & Trim(Replace(Replace(CommonFxn.PErrorMessage, Chr(10), ""), Chr(13), "<br />")) & "</div></td>")
                    Response.Write("<td class='GroupBorderRight'>&nbsp;</td></tr>")
                End If
            End If

            '' -- Show Error Message - Normally if Login Failed ------------------------
            If CommonFxn.GetValidationValue(100) = 1 AndAlso CommonFxn.ErrObj.id = 104 Then
                ' Do not show error msg
            Else
                If Trim(CommonFxn.ErrObj.Message) <> "" Then
                    Response.Write("<tr><td class='GroupBorderLeft'>&nbsp;</td>")
                    Response.Write("<td width='" & strCenterColumnWidth & "' Wrap align=Left class='ErrorMessage'>" & Trim(CommonFxn.ErrObj.Message) & "</td>")
                    Response.Write("<td class='GroupBorderRight'>&nbsp;</td></tr>")
                End If
            End If
            'If Trim(CommonFxn.ErrObj.ErrorMessage) <> "" Then
            '    Response.Write("<tr><td class='GroupBorderLeft'>&nbsp;</td>")
            '    Response.Write("<td width='" & strCenterColumnWidth & "' Wrap align=Left class='ErrorMessage'>" & Trim(CommonFxn.ErrObj.ErrorMessage) & "</td>")
            '    Response.Write("<td class='GroupBorderRight'>&nbsp;</td></tr>")
            'End If
            '' -------------------------------------------------------------------------

            '' -- Show Message ---------------------------------------------------------
            strValue = "If you are a registered Vendor, please login to use " & _
                " " & Trim(CommonFxn.SystemValues.Item("ProductName")) & ". If you have not yet registered, you are " & _
                " requested to contact Corporate Administrator."
            Response.Write("<tr><td class='GroupBorderLeft'>&nbsp;</td>")
            Response.Write("<td width='" & strCenterColumnWidth & "' Wrap class='NormalJutify'>" & strValue & "</td>")
            Response.Write("<td class='GroupBorderRight'>&nbsp;</td></tr>")
            Response.Write("<tr><td align='center' colspan='3' class='GroupBorderRight GroupBorderLeft FourPX'>&nbsp;</td></tr>")
            '' -------------------------------------------------------------------------

            Response.Write("<tr>")
            Response.Write("<td colspan='3' class='GroupBorderRight GroupBorderLeft GroupBorderBottom'>")
            Response.Write("<table width='100%' border='0' cellspacing='0' cellpadding='3'>")

            Response.Write("<tr>")
            Response.Write("<td align='Right' class='questext'>&nbsp;User ID</td>")
            Response.Write("<td align='left'>")
            Response.Write("<input id='txtVendorLogin' name='txtVendorLogin' type='text' class='InputText' style='width: 110px' maxlength=50 value='" & strVendorLoginID & "'>&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<tr>")
            Response.Write("<td align='Right' class='questext'>&nbsp;Password</td>")
            Response.Write("<td align='left'>")
            Response.Write("<input id='txtVendorPassword' name='txtVendorPassword' type='password' class='InputText' style='width: 110px' maxlength=50>&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")

            Response.Write("<tr>")
            Response.Write("<td align='Right' class='questext'></td>")
            Response.Write("<td align='left' class='questext'>")
            Response.Write("<input type='checkBox' id='chkTermsVendor' name='chkTermsVendor' checked>&nbsp;<a class='questions' href='javascript:LoadLink(78)'>I agree to the terms of service</a>")
            Response.Write("</td>")
            Response.Write("</tr>")

            Response.Write("<tr>")
            Response.Write("<td align='left'>&nbsp;</td>")
            Response.Write("<td align='Left' >")

            Response.Write("<input name='btnLogMeInVendor' id='btnLogMeInVendor' class='InputButtonBorder XXSmall' type='button' value='Login' accessKey='L' style='width:45px' onclick='LoginFx(9)'>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</table>")
            Response.Write("</td>")
            Response.Write("</tr>")

            '' -- Talk About Forgotten Password ----------------------------------------
            If Trim(CommonFxn.ErrObj.Message) <> "" Then
                Response.Write("<tr><td align='center' colspan='3' class='GroupBorderRight GroupBorderLeft'>&nbsp;</td></tr>")

                Response.Write("<tr><td class='GroupBorderLeft'>&nbsp;</td>")
                Response.Write("<td align='Left' class='questext SmallCaps Bold'>Forgotten Password</A></td>")
                Response.Write("<td class='GroupBorderRight'>&nbsp;</td></tr>")

                strValue = "If you have forgotten your password, please provide " & _
                    "your user id (or your email address) in the area above " & _
                    "designated as <strong>User ID</strong> and click here to retrieve your " & _
                    "<a class='AncHomePage' href='javascript:LoginFx(9)'>Password</a>.<br /><br />" & _
                    "We shall send your login details to the email address that we have on file for you."

                Response.Write("<tr><td class='GroupBorderLeft'>&nbsp;</td>")
                Response.Write("<td width='" & strCenterColumnWidth & "' Wrap class='NormalJutify'>" & strValue & "</td>")
                Response.Write("<td class='GroupBorderRight'>&nbsp;</td></tr>")

                Response.Write("<tr><td align='center' colspan='3' class='GroupBorderRight GroupBorderLeft GroupBorderBottom FourPX'>&nbsp;</td></tr>")
            End If
            '' -------------------------------------------------------------------------
            Response.Write("</table>")

        End Sub

        Private Sub btnLogonVendor_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnLogonVendor.ServerClick
            Dim strLoginVendor, strPasswordVendor As String



            strVendorLoginID = Trim(Request("txtVendorLogin"))
            strVendorPwd = Trim(Request("txtVendorPassword"))

            ' -- Check if Blank -------------------------------------------
            If Trim(strVendorLoginID) = "" Then
                CommonFxn.ErrObj.id = 2001
                Session("CommonFxn") = CommonFxn
                Exit Sub
            End If
            ' -------------------------------------------------------------           

            ' -- Validate Credentials -------------------------------------
            ' CommonFxn.User.ProcessUserOptions()
            strLoginVendor = CommonFxn.EncrypStr("", LCase(strVendorLoginID), 50)
            ' strPassword = CommonFxn.EncrypStr(LCase(strLoginID), LCase(strPwd), 50) comment by rajeev on 19-06-2018 because in upper case password not able to login.
            strPasswordVendor = CommonFxn.EncrypStr(LCase(strVendorLoginID), strVendorPwd, 50)
            'If Not CommonFxn.User.OnLogonVendor(strLoginVendor, strPasswordVendor, Request.UserHostAddress) Then
            '    'If CommonFxn.ErrObj.id = 2011 Then
            '    '    Session("Error") = CommonFxn.User.LogonMessage
            '    '    Response.Redirect(CommonFxn.GErrorPage)
            '    'End If
            '    Exit Sub
            'End If
            ' -------------------------------------------------------------           

            ' -- Check if already logged-in -------------------------------
            Try
                If Val(CommonFxn.GetValidationValue(30)) < 1 AndAlso Not CommonFxn.UserSession_Set(0) Then
                    blnCheckCuncurreny = True
                Else
                    blnCheckCuncurreny = False
                    Response.Redirect("ErrorPage.aspx")
                    Exit Sub
                End If
            Catch ex As Exception
                blnCheckCuncurreny = False

            End Try
            ' -------------------------------------------------------------           
            ' -- Set Environment ------------------------------------------
            'CommonFxn.UserSession_Set(7)
            ' CommonFxn.ErrObj.id = 0
            '  Session("CommonFxn") = CommonFxn
            ' -------------------------------------------------------------   
            If Not blnCheckCuncurreny Then
                CommonFxn.UserSession_Set(1)
                CommonFxn.ErrObj.id = 0
                Session("CommonFxn") = CommonFxn

                ' -- Check if Password Expired --------------------------------
                If CommonFxn.User.UserPreferences.Item("PasswordExpired") > 0 Then           ' Redirect to Set Password
                    Response.Redirect("Helps/SetPassword.aspx?OptionID=&UserID=" & CommonFxn.User.ID & "&PwdExpired=1")
                    Exit Sub
                End If
                ' -------------------------------------------------------------           

                '==============================================================
                '' -- Redirect to Redirect URL if any -------------------------
                If (Not IsNothing(Session("RedirectURL"))) Then
                    Dim url = Session("RedirectURL")
                    Session("RedirectURL") = Nothing
                    Response.Redirect(url)
                End If

                '' -- Redirect to Dashboard ------------------------------------
                sValue = Trim(CommonFxn.User.UserPreferences.Item("DashboardOptionID"))
                If Trim(sValue) <> "" Then
                    Response.Redirect("DashboardNav.aspx?LinkType=O&LinkID=" & Trim(sValue))            ' Redirect to User Home 
                    Exit Sub
                End If

                Response.Redirect("VendorDashboard.aspx")
                ' Ask for Dashboard View to Choose
                'If CBool(Trim(CommonFxn.User.UserPreferences.Item("DashboardViewAlert"))) Then
                '    blnChooseDashboard = True
                'Else
                '    Response.Redirect("VendorDashboard.aspx")            ' Redirect to BuyerEase Home 
                'End If
                ' '' ------------------------------------------------------------- 

            End If
        End Sub


        Private Sub btnGetPwdCustomer_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnGetPwdCustomer.ServerClick
            Dim strLoginCustomer, strUserID As String

            strCustomerLoginID = Trim(Request("txtCustomerLogin"))
            strLoginCustomer = CommonFxn.EncrypStr("", LCase(strCustomerLoginID), 50)
            strUserID = FrontObject.RetrieveInfo("UserMaster", " LoginName = '" & Replace(strLoginCustomer, "'", "''") & "' Or Upper(LTrim(RTrim(Email))) = '" & UCase(Trim(Replace(strCustomerLoginID, "'", "''"))) & "' ", "pUserID")

            If Trim(strUserID) = "" Then
                CommonFxn.ErrObj.id = 2006
                Exit Sub
            End If

            Dim MailObject As New SendingMails(CommonFxn)

            If Not MailObject.SendForgottenPasswordMail(strUserID) Then
                CommonFxn.ErrObj.id = 2006
                Exit Sub
            End If
            CommonFxn.ErrObj.id = 2007
        End Sub

#End Region

#Region " Customer Login "
        Public Sub LogMeInLayoutCustomer()
            ' If Not CommonFxn.User.LoggedIn Then Exit Sub
            ' If CommonFxn.ErrObj.id > 0 Then If CommonFxn.ErrObj.id <= 2000 Or CommonFxn.ErrObj.id >= 2100 Then Exit Sub
            Dim strValue, strCenterColumnWidth As String

            strCenterColumnWidth = "280"

            Response.Write("<table border='0' cellpadding='0' cellspacing='0' id='login' style='width:34%;float:left;margin-right:5px;'>")
            Response.Write("<tr>")
            Response.Write("<td width='30' height='30' class='GroupHead'>&nbsp;</td>") ' <img src='sysImages/HomeImages/link-leftblue.gif' width='30' height='20' />
            Response.Write("<td width='" & strCenterColumnWidth & "' align='center' class='GroupHead Normal'>CUSTOMER LOGIN</td>")
            Response.Write("<td width='30' class='GroupHead' align='right'>&nbsp;</td>") '<img src='sysImages/HomeImages/link-rightblue.gif' width='30' height='20' />
            Response.Write("</tr>")
            Response.Write("<tr><td align='center' colspan='3' class='GroupBorderRight GroupBorderLeft FourPX'>&nbsp;</td></tr>")

            ' Do not show payment outstanding message - by mohit on 22 Jan 2016
            If CommonFxn.GetValidationValue(100) <> 1 Then
                '' -- Show Error Message - if Payment is outstanding -----------------------
                If CommonFxn.ErrObj.id = 104 And Trim(CommonFxn.PErrorMessage) <> "" Then
                    Response.Write("<tr><td class='GroupBorderLeft'>&nbsp;</td>")
                    Response.Write("<td width='" & strCenterColumnWidth & "' Wrap align=Left class='ErrorMessage'><div align='justify'>" & Trim(Replace(Replace(CommonFxn.PErrorMessage, Chr(10), ""), Chr(13), "<br />")) & "</div></td>")
                    Response.Write("<td class='GroupBorderRight'>&nbsp;</td></tr>")
                End If
            End If

            '' -- Show Error Message - Normally if Login Failed ------------------------
            If CommonFxn.GetValidationValue(100) = 1 AndAlso CommonFxn.ErrObj.id = 104 Then
                ' Do not show error msg
            Else
                If Trim(CommonFxn.ErrObj.Message) <> "" Then
                    Response.Write("<tr><td class='GroupBorderLeft'>&nbsp;</td>")
                    Response.Write("<td width='" & strCenterColumnWidth & "' Wrap align=Left class='ErrorMessage'>" & Trim(CommonFxn.ErrObj.Message) & "</td>")
                    Response.Write("<td class='GroupBorderRight'>&nbsp;</td></tr>")
                End If
            End If
            'If Trim(CommonFxn.ErrObj.ErrorMessage) <> "" Then
            '    Response.Write("<tr><td class='GroupBorderLeft'>&nbsp;</td>")
            '    Response.Write("<td width='" & strCenterColumnWidth & "' Wrap align=Left class='ErrorMessage'>" & Trim(CommonFxn.ErrObj.ErrorMessage) & "</td>")
            '    Response.Write("<td class='GroupBorderRight'>&nbsp;</td></tr>")
            'End If
            '' -------------------------------------------------------------------------

            '' -- Show Message ---------------------------------------------------------
            strValue = "If you are a registered Customer, please login to use " & _
                " " & Trim(CommonFxn.SystemValues.Item("ProductName")) & ". If you have not yet registered, you are " & _
                " requested to contact Corporate Administrator."
            Response.Write("<tr><td class='GroupBorderLeft'>&nbsp;</td>")
            Response.Write("<td width='" & strCenterColumnWidth & "' Wrap class='NormalJutify'>" & strValue & "</td>")
            Response.Write("<td class='GroupBorderRight'>&nbsp;</td></tr>")
            Response.Write("<tr><td align='center' colspan='3' class='GroupBorderRight GroupBorderLeft FourPX'>&nbsp;</td></tr>")
            '' -------------------------------------------------------------------------

            Response.Write("<tr>")
            Response.Write("<td colspan='3' class='GroupBorderRight GroupBorderLeft GroupBorderBottom'>")
            Response.Write("<table width='100%' border='0' cellspacing='0' cellpadding='3'>")

            Response.Write("<tr>")
            Response.Write("<td align='Right' class='questext'>&nbsp;User ID</td>")
            Response.Write("<td align='left'>")
            Response.Write("<input id='txtCustomerLogin' name='txtCustomerLogin' type='text' class='InputText' style='width: 110px' maxlength=50 value='" & strCustomerLoginID & "'>&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<tr>")
            Response.Write("<td align='Right' class='questext'>&nbsp;Password</td>")
            Response.Write("<td align='left'>")
            Response.Write("<input id='txtCustomerPassword' name='txtCustomerPassword' type='password' class='InputText' style='width: 110px' maxlength=50>&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")

            Response.Write("<tr>")
            Response.Write("<td align='Right' class='questext'></td>")
            Response.Write("<td align='left' class='questext'>")
            Response.Write("<input type='checkBox' id='chkTermsCustomer' name='chkTermsCustomer' checked>&nbsp;<a class='questions' href='javascript:LoadLink(78)'>I agree to the terms of service</a>")
            Response.Write("</td>")
            Response.Write("</tr>")

            Response.Write("<tr>")
            Response.Write("<td align='left'>&nbsp;</td>")
            Response.Write("<td align='Left' >")

            Response.Write("<input name='btnLogMeInCustomer' id='btnLogMeInCustomer' class='InputButtonBorder XXSmall' type='button' value='Login' accessKey='L' style='width:45px' onclick='LoginFx(10)'>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</table>")
            Response.Write("</td>")
            Response.Write("</tr>")

            '' -- Talk About Forgotten Password ----------------------------------------
            If Trim(CommonFxn.ErrObj.Message) <> "" Then
                Response.Write("<tr><td align='center' colspan='3' class='GroupBorderRight GroupBorderLeft'>&nbsp;</td></tr>")

                Response.Write("<tr><td class='GroupBorderLeft'>&nbsp;</td>")
                Response.Write("<td align='Left' class='questext SmallCaps Bold'>Forgotten Password</A></td>")
                Response.Write("<td class='GroupBorderRight'>&nbsp;</td></tr>")

                strValue = "If you have forgotten your password, please provide " & _
                    "your user id (or your email address) in the area above " & _
                    "designated as <strong>User ID</strong> and click here to retrieve your " & _
                    "<a class='AncHomePage' href='javascript:LoginFx(10)'>Password</a>.<br /><br />" & _
                    "We shall send your login details to the email address that we have on file for you."

                Response.Write("<tr><td class='GroupBorderLeft'>&nbsp;</td>")
                Response.Write("<td width='" & strCenterColumnWidth & "' Wrap class='NormalJutify'>" & strValue & "</td>")
                Response.Write("<td class='GroupBorderRight'>&nbsp;</td></tr>")

                Response.Write("<tr><td align='center' colspan='3' class='GroupBorderRight GroupBorderLeft GroupBorderBottom FourPX'>&nbsp;</td></tr>")
            End If
            '' -------------------------------------------------------------------------
            Response.Write("</table>")

        End Sub

        Private Sub btnLogonCustomer_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnLogonCustomer.ServerClick
            Dim strLoginCustomer, strPasswordCustomer As String
            strCustomerLoginID = Trim(Request("txtCustomerLogin"))
            strCustomerPwd = Trim(Request("txtCustomerPassword"))

            ' -- Check if Blank -------------------------------------------
            If Trim(strCustomerLoginID) = "" Then
                CommonFxn.ErrObj.id = 2001
                Session("CommonFxn") = CommonFxn
                Exit Sub
            End If
            ' -------------------------------------------------------------           

            ' -- Validate Credentials -------------------------------------
            ' CommonFxn.User.ProcessUserOptions()
            strLoginCustomer = CommonFxn.EncrypStr("", LCase(strCustomerLoginID), 50)
            ' strPassword = CommonFxn.EncrypStr(LCase(strLoginID), LCase(strPwd), 50) comment by rajeev on 19-06-2018 because in upper case password not able to login.
            strPasswordCustomer = CommonFxn.EncrypStr(LCase(strCustomerLoginID), strCustomerPwd, 50)
            'If Not CommonFxn.User.OnLogonCustomer(strLoginCustomer, strPasswordCustomer, Request.UserHostAddress) Then
            '    'If CommonFxn.ErrObj.id = 2011 Then
            '    '    Session("Error") = CommonFxn.User.LogonMessage
            '    '    Response.Redirect(CommonFxn.GErrorPage)
            '    'End If
            '    Exit Sub
            'End If
            ' -------------------------------------------------------------           

            ' -- Check if already logged-in -------------------------------
            Try
                If Val(CommonFxn.GetValidationValue(30)) < 1 AndAlso Not CommonFxn.UserSession_Set(0) Then
                    blnCheckCuncurreny = True
                Else
                    blnCheckCuncurreny = False
                    Response.Redirect("ErrorPage.aspx")
                    Exit Sub
                End If
            Catch ex As Exception
                blnCheckCuncurreny = False

            End Try
            ' -------------------------------------------------------------           
            ' -- Set Environment ------------------------------------------
            'CommonFxn.UserSession_Set(7)
            ' CommonFxn.ErrObj.id = 0
            '  Session("CommonFxn") = CommonFxn
            ' -------------------------------------------------------------   
            If Not blnCheckCuncurreny Then
                CommonFxn.UserSession_Set(1)
                CommonFxn.ErrObj.id = 0
                Session("CommonFxn") = CommonFxn

                ' -- Check if Password Expired --------------------------------
                If CommonFxn.User.UserPreferences.Item("PasswordExpired") > 0 Then           ' Redirect to Set Password
                    Response.Redirect("Helps/SetPassword.aspx?OptionID=&UserID=" & CommonFxn.User.ID & "&PwdExpired=1")
                    Exit Sub
                End If
                ' -------------------------------------------------------------           

                '==============================================================
                '' -- Redirect to Redirect URL if any -------------------------
                If (Not IsNothing(Session("RedirectURL"))) Then
                    Dim url = Session("RedirectURL")
                    Session("RedirectURL") = Nothing
                    Response.Redirect(url)
                End If

                '' -- Redirect to Dashboard ------------------------------------
                sValue = Trim(CommonFxn.User.UserPreferences.Item("DashboardOptionID"))
                If Trim(sValue) <> "" Then
                    Response.Redirect("DashboardNav.aspx?LinkType=O&LinkID=" & Trim(sValue))            ' Redirect to User Home 
                    Exit Sub
                End If
                Response.Redirect("CustomerDashboard.aspx")

                ' Ask for Dashboard View to Choose
                'If CBool(Trim(CommonFxn.User.UserPreferences.Item("DashboardViewAlert"))) Then
                '    blnChooseDashboard = True
                'Else
                '    Response.Redirect("CustomerDashboard.aspx")            ' Redirect to BuyerEase Home 
                'End If
                ' '' ------------------------------------------------------------- 

            End If
        End Sub


        Private Sub btnGetPwdVendor_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnGetPwdVendor.ServerClick
            Dim strLoginVendor, strUserID As String

            strVendorLoginID = Trim(Request("txtVendorLogin"))
            strLoginVendor = CommonFxn.EncrypStr("", LCase(strVendorLoginID), 50)
            strUserID = FrontObject.RetrieveInfo("UserMaster", " LoginName = '" & Replace(strLoginVendor, "'", "''") & "' Or Upper(LTrim(RTrim(Email))) = '" & UCase(Trim(Replace(strVendorLoginID, "'", "''"))) & "' ", "pUserID")

            If Trim(strUserID) = "" Then
                CommonFxn.ErrObj.id = 2006
                Exit Sub
            End If

            Dim MailObject As New SendingMails(CommonFxn)

            If Not MailObject.SendForgottenPasswordMail(strUserID) Then
                CommonFxn.ErrObj.id = 2006
                Exit Sub
            End If
            CommonFxn.ErrObj.id = 2007
        End Sub

#End Region

#Region " About The Product "
        Public Sub DisplayAboutTheProduct()
            Dim strMessage, strValue As String
            strValue = FrontObject.RetrieveInfo("CompanyMaster", "1=1", "CompanyDescr")
            strValue = Replace(Replace(strValue, Chr(10), ""), Chr(13), "<br />")

            strMessage = "<p align='justify' class='questext2'>" & strValue & "</p>"
            strMessage = Replace(Replace(strMessage, "&lt;", "<"), "&gt;", ">")
            Response.Write("<table align='center' width='80%' border='0' cellpadding='0' cellspacing='0'>")
            Response.Write("<tr><td class='questext2'>" & strMessage & "</td></tr>")
            Response.Write("</table>")
        End Sub
#End Region

#Region "Client Side Code"
        Private Sub BuildClientSideScript()
            Dim sbScript As New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.LoginPage,BuyerEaseBH.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='Scripts/HomePageJS.js'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('LOGINPAGE', LoginPage, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)

            ' ----- Logme IN -------------------------------------------
            sbScript.Append("function LoginFx(jForm) {" & vbNewLine)
            sbScript.Append("  switch (jForm) {" & vbNewLine)
            sbScript.Append("       case 7:	        // LogIN " & vbNewLine)
            sbScript.Append("               if (ValidateForm(0)) ClickServerSideButton('" & btnLogon.ClientID & "'); " & vbNewLine)
            sbScript.Append("               break;" & vbNewLine)

            sbScript.Append("       case 8:         // Mail me my Password " & vbNewLine)
            sbScript.Append("               if (ValidateForm(1)) ClickServerSideButton('" & btnGetPwd.ClientID & "'); " & vbNewLine)
            sbScript.Append("               break;" & vbNewLine)


            sbScript.Append("       case 9:	        // LogonVendor " & vbNewLine)
            sbScript.Append("               if (ValidateFormVendor(0)) ClickServerSideButton('" & btnLogonVendor.ClientID & "'); " & vbNewLine)
            sbScript.Append("               break;" & vbNewLine)

            sbScript.Append("       case 10:	        // LogonCustomer " & vbNewLine)
            sbScript.Append("               if (ValidateFormCustomer(0)) ClickServerSideButton('" & btnLogonCustomer.ClientID & "'); " & vbNewLine)
            sbScript.Append("               break;" & vbNewLine)


            sbScript.Append("    } // switch " & vbNewLine)
            sbScript.Append("}" & vbNewLine)




            'Function ValidateForm'
            sbScript.Append("function ValidateForm(jCallFrom) { " & vbNewLine)
            sbScript.Append("       var strMessage='', ObjTxtLogin;" & vbNewLine)
            sbScript.Append("       ObjTxtLogin = GetValueObj('txtLogin');" & vbNewLine)

            sbScript.Append("       if(jCallFrom==1)" & vbNewLine)
            sbScript.Append("           strMessage = 'Please provide your user id (or your email address) in the designated area so that your login details can be sent to the email address that we have on file for you';	" & vbNewLine)
            sbScript.Append("       else " & vbNewLine)
            sbScript.Append("           strMessage = 'Please specify your user id in the designated area to login you in!';" & vbNewLine)

            sbScript.Append("       if(ObjTxtLogin != null && IsBlank(ObjTxtLogin.value)) {" & vbNewLine)
            sbScript.Append("           alert(strMessage);" & vbNewLine)
            sbScript.Append("           ObjTxtLogin.focus();" & vbNewLine)
            sbScript.Append("           return false;" & vbNewLine)
            sbScript.Append("       }" & vbNewLine)

            sbScript.Append("       if(GetValueByID('chkTerms','nchk') < 1){" & vbNewLine)
            sbScript.Append("           alert('You cannot proceed without agreeing to the terms of use.');" & vbNewLine)
            sbScript.Append("           return false;" & vbNewLine)
            sbScript.Append("       } " & vbNewLine)

            sbScript.Append("       return true;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------



            'Function Validate Vendor'
            sbScript.Append("function ValidateFormVendor(jCallFrom) { " & vbNewLine)
            sbScript.Append("       var strMessage='', ObjTxtLoginVendor;" & vbNewLine)
            sbScript.Append("       ObjTxtLoginVendor = GetValueObj('txtVendorLogin');" & vbNewLine)

            sbScript.Append("       if(jCallFrom==1)" & vbNewLine)
            sbScript.Append("           strMessage = 'Please provide your user id (or your email address) in the designated area so that your login details can be sent to the email address that we have on file for you';	" & vbNewLine)
            sbScript.Append("       else " & vbNewLine)
            sbScript.Append("           strMessage = 'Please specify your user id in the designated area to login you in!';" & vbNewLine)

            sbScript.Append("       if(ObjTxtLoginVendor != null && IsBlank(ObjTxtLoginVendor.value)) {" & vbNewLine)
            sbScript.Append("           alert(strMessage);" & vbNewLine)
            sbScript.Append("           ObjTxtLoginVendor.focus();" & vbNewLine)
            sbScript.Append("           return false;" & vbNewLine)
            sbScript.Append("       }" & vbNewLine)

            sbScript.Append("       if(GetValueByID('chkTermsVendor','nchk') < 1){" & vbNewLine)
            sbScript.Append("           alert('You cannot proceed without agreeing to the terms of use.');" & vbNewLine)
            sbScript.Append("           return false;" & vbNewLine)
            sbScript.Append("       } " & vbNewLine)

            sbScript.Append("       return true;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------



            'Function Validate Customer'
            sbScript.Append("function ValidateFormCustomer(jCallFrom) { " & vbNewLine)
            sbScript.Append("       var strMessage='', ObjTxtLoginCustomer;" & vbNewLine)
            sbScript.Append("       ObjTxtLoginCustomer = GetValueObj('txtCustomerLogin');" & vbNewLine)

            sbScript.Append("       if(jCallFrom==1)" & vbNewLine)
            sbScript.Append("           strMessage = 'Please provide your user id (or your email address) in the designated area so that your login details can be sent to the email address that we have on file for you';	" & vbNewLine)
            sbScript.Append("       else " & vbNewLine)
            sbScript.Append("           strMessage = 'Please specify your user id in the designated area to login you in!';" & vbNewLine)

            sbScript.Append("       if(ObjTxtLoginCustomer != null && IsBlank(ObjTxtLoginCustomer.value)) {" & vbNewLine)
            sbScript.Append("           alert(strMessage);" & vbNewLine)
            sbScript.Append("           ObjTxtLoginCustomer.focus();" & vbNewLine)
            sbScript.Append("           return false;" & vbNewLine)
            sbScript.Append("       }" & vbNewLine)

            sbScript.Append("       if(GetValueByID('chkTermsCustomer','nchk') < 1){" & vbNewLine)
            sbScript.Append("           alert('You cannot proceed without agreeing to the terms of use.');" & vbNewLine)
            sbScript.Append("           return false;" & vbNewLine)
            sbScript.Append("       } " & vbNewLine)

            sbScript.Append("       return true;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------



            ' ----- Page Load ------------------------------------------
            'sbScript.Append("	_gsC1Win = '" & IIf(CBool(CommonFxn.User.ScreenType) AndAlso Trim(CommonFxn.User.Browser = "Safari"), "", C1Window1.ClientID) & "'; " & vbNewLine)
            sbScript.Append("function jsContentPageLoad() { " & vbNewLine)

            sbScript.Append("   SetServerDate(" & Chr(34) & (Now.Date.Year) & Chr(34) & "," & Chr(34) & (Now.Date.Month - 1) & Chr(34) & "," & Chr(34) & Format(Now, "dd,HH,mm,ss") & Chr(34) & ");" & vbNewLine)
            sbScript.Append("   TimeTicker();" & vbNewLine)

            sbScript.Append("   var ObjTxtLogin = GetValueObj('txtVendorLogin');" & vbNewLine)
            sbScript.Append("   if(ObjTxtLogin != null) ObjTxtLogin.focus();" & vbNewLine)

            If blnChooseDashboard Then
                sbScript.Append("   chooseDashboard();" & vbNewLine)
            End If
            sbScript.Append("}	" & vbNewLine)
            ' ----------------------------------------------------------

            '===================JS Added by Vinay
            sbScript.Append("  function LoginTest() {" & vbNewLine)
            sbScript.Append(" if (confirm('Some other user allready login with this UserID do want to continue')==true)" & vbNewLine)
            If Trim(sValue) <> "" Then
                sbScript.Append("  { SetValueByID('HdnLogin','hidden',1);__doPostBack('','');}" & vbNewLine)
            Else

                sbScript.Append("  {  SetValueByID('HdnLogin','hidden',1);__doPostBack('','');} " & vbNewLine)
            End If
            sbScript.Append(" else" & vbNewLine)
            sbScript.Append(" {  window.location = 'LoginPage.aspx';}" & vbNewLine)
            sbScript.Append(" }   " & vbNewLine)


            sbScript.Append(" </script> " & vbNewLine)
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
            If blnCheckCuncurreny Then ScriptManager.RegisterStartupScript(Me, Page.GetType, "Script", "LoginTest();", True)

        End Sub
        'Private Sub BuildClientSideScript()
        '    Dim sbScript As New System.Text.StringBuilder

        '    ' ----- Register AJAX --------------------------------------
        '    sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
        '    sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.LoginPage,BuyerEaseBH.ashx'></script>" & vbNewLine)
        '    sbScript.Append("<script type='text/javascript' language='javascript' src='Scripts/HomePageJS.js'></script>" & vbNewLine)
        '    ' ----------------------------------------------------------

        '    sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
        '    sbScript.Append(" InitJS('LOGINPAGE', LoginPage, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)

        '    ' ----- Logme IN -------------------------------------------
        '    sbScript.Append("function LoginFx(jForm) {" & vbNewLine)
        '    sbScript.Append("  switch (jForm) {" & vbNewLine)
        '    sbScript.Append("       case 7:	        // LogIN " & vbNewLine)
        '    sbScript.Append("               if (ValidateForm(0)) ClickServerSideButton('" & btnLogon.ClientID & "'); " & vbNewLine)
        '    sbScript.Append("               break;" & vbNewLine)

        '    sbScript.Append("       case 8:         // Mail me my Password " & vbNewLine)
        '    sbScript.Append("               if (ValidateForm(1)) ClickServerSideButton('" & btnGetPwd.ClientID & "'); " & vbNewLine)
        '    sbScript.Append("               break;" & vbNewLine)
        '    sbScript.Append("    } // switch " & vbNewLine)
        '    sbScript.Append("}" & vbNewLine)

        '    'Function ValidateForm'
        '    sbScript.Append("function ValidateForm(jCallFrom) { " & vbNewLine)
        '    sbScript.Append("       var strMessage='', ObjTxtLogin;" & vbNewLine)
        '    sbScript.Append("       ObjTxtLogin = GetValueObj('txtLogin');" & vbNewLine)

        '    sbScript.Append("       if(jCallFrom==1)" & vbNewLine)
        '    sbScript.Append("           strMessage = 'Please provide your user id (or your email address) in the designated area so that your login details can be sent to the email address that we have on file for you';	" & vbNewLine)
        '    sbScript.Append("       else " & vbNewLine)
        '    sbScript.Append("           strMessage = 'Please specify your user id in the designated area to login you in!';" & vbNewLine)

        '    sbScript.Append("       if(ObjTxtLogin != null && IsBlank(ObjTxtLogin.value)) {" & vbNewLine)
        '    sbScript.Append("           alert(strMessage);" & vbNewLine)
        '    sbScript.Append("           ObjTxtLogin.focus();" & vbNewLine)
        '    sbScript.Append("           return false;" & vbNewLine)
        '    sbScript.Append("       }" & vbNewLine)

        '    sbScript.Append("       if(GetValueByID('chkTerms','nchk') < 1){" & vbNewLine)
        '    sbScript.Append("           alert('You cannot proceed without agreeing to the terms of use.');" & vbNewLine)
        '    sbScript.Append("           return false;" & vbNewLine)
        '    sbScript.Append("       } " & vbNewLine)

        '    sbScript.Append("       return true;" & vbNewLine)
        '    sbScript.Append("}" & vbNewLine)
        '    ' ----------------------------------------------------------

        '    ' ----- Page Load ------------------------------------------
        '    'sbScript.Append("	_gsC1Win = '" & IIf(CBool(CommonFxn.User.ScreenType) AndAlso Trim(CommonFxn.User.Browser = "Safari"), "", C1Window1.ClientID) & "'; " & vbNewLine)
        '    sbScript.Append("function jsContentPageLoad() { " & vbNewLine)

        '    sbScript.Append("   SetServerDate(" & Chr(34) & (Now.Date.Year) & Chr(34) & "," & Chr(34) & (Now.Date.Month - 1) & Chr(34) & "," & Chr(34) & Format(Now, "dd,HH,mm,ss") & Chr(34) & ");" & vbNewLine)
        '    sbScript.Append("   TimeTicker();" & vbNewLine)

        '    sbScript.Append("   var ObjTxtLogin = GetValueObj('txtLogin');" & vbNewLine)
        '    sbScript.Append("   if(ObjTxtLogin != null) ObjTxtLogin.focus();" & vbNewLine)

        '    If blnChooseDashboard Then
        '        sbScript.Append("   chooseDashboard();" & vbNewLine)
        '    End If
        '    sbScript.Append("}	" & vbNewLine)
        '    ' ----------------------------------------------------------

        '    '===================JS Added by Vinay
        '    sbScript.Append("  function LoginTest() {" & vbNewLine)
        '    sbScript.Append(" if (confirm('Some other user allready login with this UserID do want to continue')==true)" & vbNewLine)
        '    If Trim(sValue) <> "" Then
        '        sbScript.Append("  { SetValueByID('HdnLogin','hidden',1);__doPostBack('','');}" & vbNewLine)
        '    Else

        '        sbScript.Append("  {  SetValueByID('HdnLogin','hidden',1);__doPostBack('','');} " & vbNewLine)
        '    End If
        '    sbScript.Append(" else" & vbNewLine)
        '    sbScript.Append(" {  window.location = 'LoginPage.aspx';}" & vbNewLine)
        '    sbScript.Append(" }   " & vbNewLine)


        '    sbScript.Append(" </script> " & vbNewLine)
        '    ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        '    If blnCheckCuncurreny Then ScriptManager.RegisterStartupScript(Me, Page.GetType, "Script", "LoginTest();", True)

        'End Sub
#End Region


    End Class

End Namespace
