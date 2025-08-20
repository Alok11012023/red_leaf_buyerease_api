Namespace BuyerEaseBH

    Partial Class Login
        Inherits System.Web.UI.Page
        'Protected WithEvents txtLogin As System.Web.UI.HtmlControls.HtmlInputText
        'Protected WithEvents txtPassword As System.Web.UI.HtmlControls.HtmlInputText

        Public intOK As Integer
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public strLoginID, strPwd, strQry As String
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

            ' ------------------------ Code is added for checking that if license is expired then throws error message done by AMIT TIWARI On 18-Mar-2015 -----------------------------
            If CommonFxn.ErrObj.id = 105 Then
                Session("Error") = CommonFxn.PErrorMessage
                Response.Redirect(CommonFxn.GErrorPage)
            End If
            ' ---------------------------------------------------------------------------- End -----------------------------------------------------------------------------------------

            FrontObject = New FrontCommon(CommonFxn)

            If CommonFxn.User.TimeDiff = 0 Then
                CommonFxn.User.TimeDiff = Val(Request("TimeDiff"))
                Session("CommonFxn") = CommonFxn
            End If
            Me.Title = "Login"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#End Region

#Region " Login "
        Private Sub btnLogon_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnLogon.ServerClick
            Dim strLogin, strPassword As String
            strLoginID = Trim(Request("txtLogin"))
            strPwd = Trim(Request("txtPassword"))

            If Trim(strLoginID) = "" Then
                CommonFxn.ErrObj.id = 2001
                Session("CommonFxn") = CommonFxn
                Exit Sub
            End If
            ' CommonFxn.User.ProcessUserOptions()
            strLogin = CommonFxn.EncrypStr("", LCase(strLoginID), 50)
            strPassword = CommonFxn.EncrypStr(LCase(strLoginID), LCase(strPwd), 50)

            If Not CommonFxn.User.OnLogon(strLogin, strPassword, Request.UserHostAddress) Then
                If CommonFxn.ErrObj.id = 2011 Then
                    Session("Error") = CommonFxn.User.LogonMessage
                    Response.Redirect(CommonFxn.GErrorPage)
                End If
                Exit Sub
            End If
            CommonFxn.ErrObj.id = 0
            Session("CommonFxn") = CommonFxn

            'Response.Redirect("DashboardNav.aspx")            ' Redirect to User Home OR BuyerEase Home 
            intOK = 1
        End Sub
#End Region

#Region " Request Password "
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

#Region " About The Product "
        Public Function LoadAboutTheProduct() As String
            Dim strMessage, strValue As String
            strMessage = ""
            If Not IsNothing(CommonFxn.Company) Then
                If Trim(CommonFxn.Company.Company.Item("CompanyLogoImage")) <> "" Then
                    strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & _
                     "/ImageThumb/frmThumbNail.aspx?ImageName=" & Replace(CommonFxn.Company.Company.Item("CompanyLogoImage"), "/", "!~|") & _
                     "&Width=242&Height=67"
                    strMessage = "<div align='center'><img src='" & strValue & "'></div>"
                End If
            End If
            strMessage &= "<p align='justify' class='questions'>" & Replace(Replace(FrontObject.RetrieveInfo("CompanyMaster", "1=1", "CompanyDescr"), Chr(10), ""), Chr(13), "<br />") & "</p>"
            Return Replace(Replace(strMessage, "&lt;", "<"), "&gt;", ">")
        End Function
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
            sbScript.Append(" InitJS('LOGIN', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
