Namespace BuyerEaseBH

    Partial Class ProcessMail
        Inherits System.Web.UI.Page
#Region " Class level variables "
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public RepMail As RepFxnMail
        Public strOptionID As String
        Public bRobot As Boolean
        Public iNotSuccess As Integer
        Public intRptTrue, IntTNATrue As Integer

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

#End Region

#Region " Page Load "
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            Ajax.Utility.RegisterTypeForAjax(GetType(ProcessMail))
            intRptTrue = 0 : IntTNATrue = 0
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            strOptionID = Trim(Request("OptionID"))

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            bRobot = Not CommonFxn.User.LoggedIn And UCase(Trim(Request("OpenFrom"))) = "WIN"
            If bRobot Then
                If Not ValidateRobot() Then
                    Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
                    Exit Sub
                End If
            ElseIf Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
                Exit Sub
            End If

            PrepareReport()
            Me.Title = "Generate Reports"

        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        'Protected Sub Page_Unload(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Unload
        '    Session("RepMail") = Nothing
        'End Sub
#End Region

        Private Function ValidateRobot() As Boolean
            Dim openFrom, regKey, version, sLoginID, sPwd As String
            openFrom = Trim(Request("OpenFrom"))
            sLoginID = Trim(Request("LoginID")) : sLoginID = Trim(CommonFxn.DecrypStr(sLoginID.Replace(" ", "+")))
            regKey = Trim(Request("regKey")) : regKey = Trim(CommonFxn.DecrypStr(regKey.Replace(" ", "+")))
            version = Trim(Request("Ver")) : version = Trim(CommonFxn.DecrypStr(version.Replace(" ", "+")))


            '------------- For Windows App --------------------------
            If Not (Trim(CommonFxn.SystemValues.Item("RegistrationKey")) = regKey And Trim(CommonFxn.SystemValues.Item("Version")) = version) Then Return False
            '--------------------------------------------------------

            '------------- Fetch Pawd -------------------------------
          
            sLoginID = CommonFxn.EncrypStr("", LCase(sLoginID), 50)
            sPwd = FrontObject.RetrieveInfo("UserMaster", "LoginName = '" & sLoginID & "'", "Password", True)
            If String.IsNullOrEmpty(sPwd) Then Return False

            '--------------------------------------------------------

            '------------- LogMe IN ---------------------------------
            If Not CommonFxn.User.OnLogon(sLoginID, sPwd, Request.UserHostAddress) Then Return False
            '--------------------------------------------------------
            Return True
        End Function

        Private Sub PrepareReport()
            ' -- Prepare Report due to send -----------------------------
            RepMail = New RepFxnMail(CommonFxn, strOptionID)
            RepMail.LoadReportSet()

            'For TNA Alert Activity For GMax By Deepak(02Jul2015)
            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~58")) > 0 Then
                RepMail.LoadTNAAlertSet(Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~58")))
                IntTNATrue = RepMail.TotalTNA
            End If

            Session("RepMail") = RepMail
            intRptTrue = RepMail.TotalReports
           

            ' -----------------------------------------------------------
        End Sub

#Region " Send Mails "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.ReadWrite)> _
        Public Function PrepareToSend() As String
            Dim blnSuccess As Boolean

            ' -- Make Send Mail Object ----------------------------------
            RepMail = HttpContext.Current.Session("RepMail")
            ' -----------------------------------------------------------

            ' -- Initialize Mail Object ---------------------------------
            blnSuccess = False
            Try
                blnSuccess = RepMail.PrepareToSend()
            Catch ex As Exception
                PrepareToSend = "1|" & "Could Not initialize Mail Object!"
                Exit Function
            End Try
            HttpContext.Current.Session("RepMail") = RepMail
            ' -----------------------------------------------------------

            ' -- Build Message ------------------------------------------
            If blnSuccess Then
                PrepareToSend = "0|" & Format(RepMail.TotalReports, "##,##0")
            Else
                PrepareToSend = "1|" & Trim(RepMail.ErrorMessage)
            End If
            ' -----------------------------------------------------------
        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.ReadWrite)> _
        Public Function FetchNextReport() As String
            Dim strReportString As String

            RepMail = HttpContext.Current.Session("RepMail")

            If RepMail.ReportLoop < RepMail.TotalReports Then
                strReportString = RepMail.FetchReport
                If Trim(strReportString) <> "" Then
                    FetchNextReport = "0|" & Format(RepMail.ReportLoop + 1, "##,##0") _
                        & "|" & Format(RepMail.TotalReports, "##,##0") _
                        & "|" & strReportString
                Else
                    FetchNextReport = "1|" & Trim(RepMail.ErrorMessage)
                End If
            Else
                FetchNextReport = "9|" & Format(RepMail.SuccessReportCount, "##,##0") _
                    & "|" & Format(RepMail.TotalReports, "##,##0")
            End If
            HttpContext.Current.Session("RepMail") = RepMail
        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.ReadWrite)> _
        Public Function GenerateNextReport() As String
            Dim blnSuccess As Boolean

            RepMail = HttpContext.Current.Session("RepMail")
            If RepMail.ReportLoop < RepMail.TotalReports Then
                blnSuccess = RepMail.GenerateReport()
                If blnSuccess And Not RepMail.HasData Then
                    GenerateNextReport = "7|" & "report has NO Data"

                ElseIf blnSuccess Then
                    GenerateNextReport = "0|" & "report generated"
                Else
                    RepMail.MoveToNextReport()
                    GenerateNextReport = "1|" & Trim(RepMail.ErrorMessage)
                End If
            Else
                GenerateNextReport = "9|"
            End If
            HttpContext.Current.Session("RepMail") = RepMail
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.ReadWrite)> _
        Public Function FetchNextRecipient() As String
            Dim strRecipient As String

            RepMail = HttpContext.Current.Session("RepMail")

            If RepMail.MailLoop < RepMail.TotalMails Then
                strRecipient = RepMail.FetchRecipient
                If Trim(strRecipient) <> "" Then
                    FetchNextRecipient = "0|" & Format(RepMail.MailLoop + 1, "##,##0") _
                        & "|" & Format(RepMail.TotalMails, "##,##0") _
                        & "|" & strRecipient
                Else
                    FetchNextRecipient = "1|" & Trim(RepMail.ErrorMessage)
                End If
            Else
                FetchNextRecipient = "9|" & Format(RepMail.SuccessMailCount, "##,##0") _
                    & "|" & Format(RepMail.TotalMails, "##,##0")
            End If
            HttpContext.Current.Session("RepMail") = RepMail
        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.ReadWrite)> _
        Public Function SendNextMail() As String
            Dim blnSuccess As Boolean

            RepMail = HttpContext.Current.Session("RepMail")
            If RepMail.MailLoop < RepMail.TotalMails Then
                blnSuccess = RepMail.SendMail()
                If blnSuccess Then
                    SendNextMail = "0|" & "mail sent"
                Else
                    SendNextMail = "1|" & Trim(RepMail.ErrorMessage)
                End If
            Else
                SendNextMail = "9|"
            End If
            HttpContext.Current.Session("RepMail") = RepMail
        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.ReadWrite)> _
        Public Sub UpdateReportDone()
            RepMail = HttpContext.Current.Session("RepMail")
            RepMail.SetReportNextDue()
            HttpContext.Current.Session("RepMail") = RepMail
        End Sub
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.ReadWrite)> _
        Public Function ProcessComplete() As String
            Return "9|"
        End Function
#End Region

#Region "Send TNA Alert"
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.ReadWrite)> _
        Public Function PrepareToSendTNA() As String
            Dim blnSuccess As Boolean

            ' -- Make Send Mail Object ----------------------------------
            RepMail = HttpContext.Current.Session("RepMail")
            ' -----------------------------------------------------------

            ' -- Initialize Mail Object ---------------------------------
            blnSuccess = False
            Try
                blnSuccess = RepMail.PrepareToSend()
            Catch ex As Exception
                PrepareToSendTNA = "1|" & "Could Not initialize Mail Object!"
                Exit Function
            End Try
            HttpContext.Current.Session("RepMail") = RepMail
            ' -----------------------------------------------------------

            ' -- Build Message ------------------------------------------
            If blnSuccess Then
                PrepareToSendTNA = "0|" & Format(RepMail.TotalTNA, "##,##0")
            Else
                PrepareToSendTNA = "1|" & Trim(RepMail.ErrorMessage)
            End If
            ' -----------------------------------------------------------
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.ReadWrite)> _
        Public Function FetchNextTNAAlert() As String
            Dim strReportString As String

            RepMail = HttpContext.Current.Session("RepMail")

            If RepMail.TNALoop < RepMail.TotalTNA Then
                strReportString = RepMail.FetchTNAAlert
                If Trim(strReportString) <> "" Then
                    FetchNextTNAAlert = "0|" & Format(RepMail.TNALoop + 1, "##,##0") _
                        & "|" & Format(RepMail.TotalTNA, "##,##0") _
                        & "|" & strReportString
                Else
                    FetchNextTNAAlert = "1|" & Trim(RepMail.ErrorMessage)
                End If
            Else
                FetchNextTNAAlert = "9|" & Format(RepMail.SuccessTNACount, "##,##0") _
                    & "|" & Format(RepMail.TotalTNA, "##,##0")
            End If
            HttpContext.Current.Session("RepMail") = RepMail
        End Function
        
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.ReadWrite)> _
        Public Function GenerateTNAAlertAndSend() As String
            Dim blnSuccess As Boolean
            RepMail = HttpContext.Current.Session("RepMail")

            'Genrate And Send Mail Start
            If RepMail.TNALoop < RepMail.TotalTNA Then
                blnSuccess = RepMail.GenerateTNAAlert_And_Send()
                If blnSuccess And Not RepMail.HasData Then
                    GenerateTNAAlertAndSend = "7|" & "user emailid not exists."
                ElseIf blnSuccess Then
                    RepMail.MoveToNextTNA()
                    GenerateTNAAlertAndSend = "0|" & "mail sent"
                Else
                    RepMail.MoveToNextTNA()
                    GenerateTNAAlertAndSend = "1|" & Trim(RepMail.ErrorMessage)
                End If
            Else
                GenerateTNAAlertAndSend = "9|"
            End If

            'Genrate And Send Mail Start
            HttpContext.Current.Session("RepMail") = RepMail
        End Function

#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.ProcessMail,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('PROCESSMAIL', ProcessMail, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            
            'Old Method Change For GMAx By Deepak(03July 2015)
            'If bRobot Then sbScript.Append(" GenerateReports();" & vbNewLine)
            If bRobot Then sbScript.Append(" GenerateAndSendMailCommon();" & vbNewLine)

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
