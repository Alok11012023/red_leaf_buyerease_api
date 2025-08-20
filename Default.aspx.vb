Namespace BuyerEaseBH

    Partial Class DefaultNew
        Inherits System.Web.UI.Page
        ' Database Login

        Public CommonFxn As CommonLayer.Common
        Public blnProceedWithLogin As Boolean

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

        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            'Put user code to initialize the page here
            Dim ds As System.Data.DataSet
            CommonFxn = Session("CommonFxn")

            blnProceedWithLogin = False

            If Not Page.IsPostBack And CommonFxn.ErrObj.id = 1107 Then
                ds = CommonFxn.FillFromXML(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathSystemFiles) & "DataAuthentication.xml")
                txtDBUser.Value = Trim(CommonFxn.DecrypStr("", ds.Tables(0).Rows(0).Item("UserName"), 50))
                txtDBServer.Value = Trim(CommonFxn.DecrypStr(txtDBServer.Value, ds.Tables(0).Rows(0).Item("Server"), 50))
                txtDBPassword.Value = Trim(CommonFxn.DecrypStr(txtDBPassword.Value, ds.Tables(0).Rows(0).Item("Password"), 50))
                txtDBName.Value = Trim(CommonFxn.DecrypStr(txtDBName.Value, ds.Tables(0).Rows(0).Item("DataBaseName"), 50))
                txtServerUserName.Value = Trim(CommonFxn.DecrypStr(txtDBServer.Value, ds.Tables(0).Rows(0).Item("ServerUserName"), 50))
                txtServerPassword.Value = Trim(CommonFxn.DecrypStr(txtDBPassword.Value, ds.Tables(0).Rows(0).Item("ServerPassword"), 50))
                txtServerDomain.Value = Trim(CommonFxn.DecrypStr(txtServerDomain.Value, ds.Tables(0).Rows(0).Item("ServerDomain"), 50))
                txtFTPPath.Value = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathServerPath)
                txtGlobalWebPath.Value = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebGlobal)
            End If

            If CommonFxn.ErrObj.id = 105 Then
                Session("Error") = CommonFxn.PErrorMessage
                Response.Redirect(CommonFxn.GErrorPage)
            ElseIf CommonFxn.ErrObj.id = 0 Or CommonFxn.ErrObj.id = 104 Or CommonFxn.ErrObj.id = 2001 Then
                blnProceedWithLogin = True
                ' Response.Redirect("LoginPage.aspx")   ' Redirect to Login Form
            End If
            Me.Title = "Welcome to " & Trim(CommonFxn.SystemValues.Item("ProductName")) & " - A Tool to simplify buying process"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            trErrorMessage.Visible = Trim(CommonFxn.ErrObj.Message) <> ""
            tdErrorMessage.InnerHtml = Trim(CommonFxn.ErrObj.Message)

            trForm.Visible = CommonFxn.ErrObj.id = 1107

            BuildClientSideScript()
        End Sub
        Private Sub btnConnect_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnConnect.ServerClick
            If Not CommonFxn.CheckDBPassword(Trim(txtDBServer.Value), Trim(txtDBUser.Value), Trim(txtDBPassword.Value), Trim(txtDBName.Value), _
                                             Trim(txtGlobalWebPath.Value), Trim(txtFTPPath.Value), _
                                             Trim(txtServerDomain.Value), Trim(txtServerUserName.Value), Trim(txtServerPassword.Value), "") Then
                CommonFxn.ErrObj.id = 1107
                Session("CommonFxn") = CommonFxn
                Exit Sub
            End If

            CommonFxn.ErrObj.id = 0
            CommonFxn.SetDBInfo()               ' Connect to the Database 
            Session("CommonFxn") = CommonFxn
            blnProceedWithLogin = True
            ' Response.Redirect("DashboardNav.aspx")   ' Redirect to Login Form
        End Sub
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
            sbScript.Append(" InitJS('DEFAULTNEW', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            ' ---- Validate Form ---------------------------------------------------
            sbScript.Append("function ValidateForm() {" & vbNewLine)
            sbScript.Append("   if(!CheckTextFieldByID('" & txtDBServer.ClientID & "', 'Database server you want to connect to?')) return false;" & vbNewLine)
            sbScript.Append("   if(!CheckTextFieldByID('" & txtDBName.ClientID & "', 'Database Name you want to connect to?')) return false;" & vbNewLine)
            sbScript.Append("   if(!CheckTextFieldByID('" & txtDBUser.ClientID & "', 'Database User ID you want to connect as?')) return false;" & vbNewLine)
            sbScript.Append("   return true;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------            

            ' ---- Get Time Difference ---------------------------------------------
            sbScript.Append("GetTimeDiffrence();" & vbNewLine)
            sbScript.Append("function GetTimeDiffrence() {" & vbNewLine)
            sbScript.Append("   var sDate, lDate;" & vbNewLine)
            sbScript.Append("   sDate = new Date(" & (Now.Date.Year) & "," & (Now.Date.Month - 1) & "," & Format(Now, "dd,HH,mm,ss") & ");" & vbNewLine)
            sbScript.Append("   lDate = new Date();" & vbNewLine)
            sbScript.Append("   Datediff = lDate - sDate;" & vbNewLine)
            sbScript.Append("   SetValueByID('hdTimeDiff', '', Datediff / 1000);" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------            

            ' ---- Dummy Message ---------------------------------------------------
            sbScript.Append("   /* Error Message " & vbNewLine)
            sbScript.Append("    " & Trim(CommonFxn.ErrObj.ErrorMessage) & " " & vbNewLine)
            sbScript.Append("   */ " & vbNewLine)
            ' ----------------------------------------------------------------------            

            ' ---- Page Load -------------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If blnProceedWithLogin Then
                sbScript.Append("   var iScreenType = 0;" & vbNewLine)
                sbScript.Append("   if (" & Chr(34) & "ontouchstart" & Chr(34) & " in document.documentElement) iScreenType = 1;" & vbNewLine)
                sbScript.Append("   parent.location = jRootPath + '/LoginPage.aspx?TimeDiff='+GetValueByID('hdTimeDiff')+'&ScreenType='+iScreenType+'&Browser='+BrowserDetect.browser+'&OS='+BrowserDetect.OS+'';" & vbNewLine)
                sbScript.Append("   return;" & vbNewLine)
            End If
            sbScript.Append("   SetAttributeByID('" & txtDBServer.ClientID & "', '', 'select', '');" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------            


            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
